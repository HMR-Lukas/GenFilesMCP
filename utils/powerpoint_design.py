"""Presentation themes for new decks. Never rewrite an imported master."""
from dataclasses import dataclass
from typing import Literal

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn


Preset = Literal["report", "classic", "corporate", "luxury", "minimal", "technology", "dark",
                 "editorial", "industrial", "healthcare", "sustainability", "creative", "academic", "sales"]


@dataclass(frozen=True)
class Theme:
    body: str
    heading: str
    ink: str
    paper: str
    colors: str
    rule: str = "short"
    gap: int = 10
    frame: bool = False

    @property
    def palette(self):
        return self.colors.split()


THEMES = {
    "report": Theme("Carlito", "Carlito", "153947", "FFFFFF",
                    "087B73 D97537 436AAF 905F89 909831 4F95B0 B04952 58616B"),
    "corporate": Theme("Carlito", "Liberation Sans", "112E50", "FFFFFF",
                       "145DA0 008C85 BA6229 7253A4 568934 4589CA C54463 546781", "full", 9),
    "luxury": Theme("Carlito", "Caladea", "29231D", "FBF7EF",
                    "876128 463529 A55349 46736D B99356 746589 637236 805464", "fine", 15, True),
    "minimal": Theme("Liberation Sans", "Liberation Sans", "232A36", "FFFFFF",
                     "415677 7385A2 207970 994D33 7563A1 BD8738 4A8B99 924963", "fine", 14),
    "technology": Theme("Carlito", "Liberation Sans", "172153", "F5F8FF",
                        "3942CE 037F98 9848BE 007753 DB6736 C52D68 6975B0 55653B", "vertical", 9),
    "dark": Theme("Carlito", "Carlito", "ECF4FF", "101B2D",
                  "57DBCE FFAB65 83AFFF DBA4F6 CDE671 60C3FF FA8491 B6C9D9", "vertical", 12),
    "editorial": Theme("Caladea", "Caladea", "392922", "FFFCF6",
                       "A24625 276966 826299 496B98 C98C42 5B772E 94456B 776AA9", "full", 13),
    "industrial": Theme("Liberation Sans", "Liberation Sans", "222F37", "F4F5F5",
                        "AC480F 34536A 997022 137773 705D87 BC3434 577637 577998", "block", 7, True),
    "healthcare": Theme("Carlito", "Carlito", "103F4E", "F7FCFD",
                        "007574 3058A3 98612D 8443A3 449048 C84762 168BAB 696E89", "full", 12),
    "sustainability": Theme("Carlito", "Caladea", "18392F", "F6F8F1",
                            "307047 A6642F 3A668C 88722B 784984 358584 A44150 657343", "short", 13),
    "creative": Theme("Carlito", "Liberation Sans", "341A55", "FFF8F4",
                      "773AB1 E04355 13787F D5721C 385FC7 5C8034 B8357A 835C42", "block", 12),
    "academic": Theme("Liberation Serif", "Liberation Serif", "1D3047", "FFFFFF",
                      "7C2941 295981 387763 966B18 795692 A05530 526B3A 406E76", "fine", 9, True),
    "sales": Theme("Carlito", "Carlito", "20254B", "FFFFFF",
                   "C43345 17669D 0F8679 7948A4 C77C1E 648034 A43970 557691", "vertical", 8),
}


def blend(base, tint, fraction):
    return "".join(f"{round(int(base[i:i+2],16)*(1-fraction)+int(tint[i:i+2],16)*fraction):02X}"
                   for i in (0, 2, 4))


def luminance(rgb):
    components = [int(rgb[i:i+2], 16)/255 for i in (0, 2, 4)]
    linear = [v/12.92 if v <= .04045 else ((v+.055)/1.055)**2.4 for v in components]
    return sum(a*b for a, b in zip(linear, (.2126, .7152, .0722)))


def legible(foreground, background, fallback=None):
    """Choose a readable foreground for text on a solid fill."""
    light = luminance(background)
    for candidate in (foreground, fallback):
        if candidate:
            dark = luminance(candidate)
            if (max(light, dark)+.05)/(min(light, dark)+.05) >= 4.5:
                return candidate
    return "000000" if light > .179 else "FFFFFF"


def write_theme(deck, style):
    """Keep the color and font menus in PowerPoint consistent with the generated shapes."""
    if style.uses_template or not style.chart_colors:
        return
    part = deck.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
    name = "GenFiles " + (style.preset or "report")
    root.set("name", name)
    colors = root.find(".//" + qn("a:clrScheme"))
    colors.set("name", name)
    for key, value in (("dk2", style.text_color), ("lt2", style.background_color)):
        if value:
            slot = colors.find(qn("a:"+key))
            slot.clear()
            etree.SubElement(slot, qn("a:srgbClr"), val=value)
    for i, color in enumerate(style.chart_colors[:6], 1):
        slot = colors.find(qn(f"a:accent{i}"))
        slot.clear()
        etree.SubElement(slot, qn("a:srgbClr"), val=color)
    fonts = root.find(".//" + qn("a:fontScheme"))
    fonts.set("name", name)
    for key, font in (("majorFont", style.heading_font), ("minorFont", style.font_name)):
        if font:
            fonts.find(qn("a:"+key)).find(qn("a:latin")).set("typeface", font)
    part._blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def read_theme(deck):
    """Recover the public theme settings when adding a slide to our own presentation."""
    try:
        part = deck.slide_master.part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True))
        name = root.get("name", "")
        if not name.startswith("GenFiles ") or name[9:] not in THEMES:
            return {}
        scheme = root.find(".//"+qn("a:clrScheme"))

        def swatch(key):
            return scheme.find(qn("a:"+key)).find(qn("a:srgbClr")).get("val")

        body = root.find(".//"+qn("a:minorFont")).find(qn("a:latin")).get("typeface")
        return {"preset": name[9:], "font_name": body, "text_color": swatch("dk2"),
                "background_color": swatch("lt2"), "accent_color": swatch("accent1"),
                "chart_colors": [swatch("accent"+str(i)) for i in range(1, 7)]}
    except (AttributeError, KeyError, ValueError, etree.XMLSyntaxError):
        return {}
