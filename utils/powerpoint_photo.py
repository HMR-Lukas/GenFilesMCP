"""Bounded local analysis for presentation photos. No biometric data is persisted."""
from io import BytesIO

import numpy as np
from PIL import Image, ImageOps

from utils.powerpoint_design import luminance


def focus_point(stream):
    import cv2
    with Image.open(stream) as source:
        source.thumbnail((480, 480))
        pixels = np.asarray(source.convert("RGB"))
    h, w = pixels.shape[:2]
    if min(h, w) < 24:
        return .5, .5
    gray = cv2.cvtColor(pixels, cv2.COLOR_RGB2GRAY)
    cascade = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
    faces = cascade.detectMultiScale(gray, scaleFactor=1.15, minNeighbors=5, minSize=(28, 28))
    if len(faces):
        left, top = faces[:, :2].min(axis=0)
        right, bottom = (faces[:, :2]+faces[:, 2:]).max(axis=0)
        return float(left+right)/(2*w), float(top+bottom)/(2*h)
    # Favor a region with detail and color contrast over empty margins.
    edges = cv2.Canny(gray, 55, 140).astype(float)
    colors = pixels.astype(float)
    contrast = np.linalg.norm(colors-colors.mean(axis=(0, 1)), axis=2)
    weight = cv2.GaussianBlur(edges+contrast, (0, 0), max(1, min(w,h)/32))
    weight = np.maximum(0, weight - np.median(weight))
    if weight.sum() < 1:
        return .5, .5
    return tuple(float(np.average((np.arange(n)+.5)/n, weights=weight.sum(axis=axis)))
                 for axis, n in enumerate((w, h)))


def offsets(size, target, alignment, focus):
    ratio = size[0] * target[1] / (size[1] * target[0])
    hidden = max(0, 1-1/ratio), max(0, 1-ratio)
    if focus is None:
        return {"left": 0, "center": .5, "right": 1}[alignment], .5
    return tuple(max(0, min(1, (p-(1-cut)/2)/cut)) if cut else .5 for p, cut in zip(focus, hidden))


def photo_style(stream, name):
    if name == "original":
        return stream
    with Image.open(stream) as source:
        rgb = source.convert("RGB")
        if name == "monochrome":
            frame = ImageOps.grayscale(rgb).convert("RGB")
        else:
            tint = "#F29647" if name == "warm" else "#4395D5"
            frame = Image.blend(rgb, Image.new("RGB", rgb.size, tint), .13)
        out = BytesIO()
        if "A" in source.getbands() or "transparency" in source.info:
            frame.putalpha(source.convert("RGBA").getchannel("A"))
            frame.save(out, "PNG")
        else:
            frame.save(out, "JPEG", quality=94)
        out.seek(0)
        return out


def overlay(base, tone, gradient, opacity, foreground):
    if tone == "original":
        return base
    darken = tone == "dark"
    tint = (7, 28, 44) if darken else (255, 255, 255)
    if opacity is None:
        # Measure a sample grid to choose a tint for the actual foreground color.
        sample = np.asarray(base.resize((48, 32))).astype(float)
        light = luminance(foreground)
        opacity = .95
        for amount in np.arange(.15, .96, .05):
            rgb = (sample*(1-amount) + np.asarray(tint)*amount)/255
            lum = np.where(rgb <= .04045, rgb/12.92, ((rgb+.055)/1.055)**2.4) @ [.2126, .7152, .0722]
            ratio = (np.maximum(light, lum)+.05)/(np.minimum(light, lum)+.05)
            if np.percentile(ratio, 3) >= 4.5:
                opacity = float(amount)
                break
    if gradient == "none":
        return Image.blend(base, Image.new("RGB", base.size, tint), opacity)
    mask = Image.linear_gradient("L").rotate({"left": 270, "right": 90, "top": 180, "bottom": 0}[gradient])
    mask = mask.point(lambda level: round(255*opacity*min(1, .2 + level/135))).resize(base.size)
    return Image.composite(Image.new("RGB", base.size, tint), base, mask)
