"""Plan narrative order and speaker cues locally, without inferring unsupported claims."""
from typing import Literal

from pydantic import BaseModel, Field


StoryRole = Literal["opening", "context", "problem", "evidence", "options", "solution", "risks",
                    "impact", "recommendation", "decision", "next_steps", "ask", "example", "practice",
                    "recap", "detail"]


class Story(BaseModel, extra="forbid"):
    arc: Literal["decision", "pitch", "briefing", "training"] = "briefing"
    audience: str = Field(min_length=1, max_length=160, pattern=r"\S")
    goal: str = Field(min_length=1, max_length=300, pattern=r"\S")
    language: Literal["de", "en"] = "de"
    duration_minutes: int = Field(10, ge=1, le=240)
    speaker_notes: bool = Field(True, description="Add speaker cues only where no notes were supplied.")


# Compatible content suggestions and relative speaking times, not mandatory layouts.
ROLES = {
    "opening": ("title", 1, "Was soll das Publikum heute mitnehmen?", "What should the audience take away today?"),
    "context": ("kpi", 2, "Wo stehen wir heute?", "Where do we stand today?"),
    "problem": ("statement", 2, "Welches konkrete Problem müssen wir lösen?", "Which concrete problem needs solving?"),
    "evidence": ("chart", 3, "Welche Zahlen stützen die Aussage?", "Which figures support this point?"),
    "options": ("comparison", 3, "Welche Alternativen stehen zur Wahl?", "What alternatives are available?"),
    "solution": ("process", 3, "Wie funktioniert der Vorschlag?", "How does the proposal work?"),
    "risks": ("summary", 2, "Was könnte schiefgehen und wie reagieren wir?", "What could go wrong and how would we respond?"),
    "impact": ("kpi", 2, "Woran messen wir den Erfolg?", "How will we measure success?"),
    "recommendation": ("statement", 2, "Welche Option empfehlen wir und warum?", "Which option do we recommend and why?"),
    "decision": ("summary", 2, "Welche Entscheidung ist heute nötig?", "What decision is needed today?"),
    "next_steps": ("roadmap", 2, "Wer übernimmt welchen nächsten Schritt?", "Who will take each next step?"),
    "ask": ("statement", 2, "Welche Zusage brauchen wir?", "What commitment are we asking for?"),
    "example": ("image", 3, "Welches Beispiel macht das Prinzip greifbar?", "Which example illustrates the principle?"),
    "practice": ("process", 4, "Wie lässt sich das selbst ausprobieren?", "How can the audience try this?"),
    "recap": ("summary", 2, "Was lässt sich morgen anwenden?", "What can the audience apply tomorrow?"),
    "detail": ("table", 3, "Welches Detail ist für das Ziel wichtig?", "Which detail matters to the goal?"),
    "section": ("section", 1, "Was ändert sich im nächsten Abschnitt?", "What changes in this section?"),
    "agenda": ("agenda", 1, "Wie führt die Agenda zum Ziel?", "How does the agenda lead to the goal?"),
}

# Each arc has an ordered spine. Short talks omit the least important slots first.
ARCS = {
    "decision": ("opening problem evidence options risks recommendation decision", "risks options problem recommendation"),
    "pitch": ("opening problem solution evidence impact risks ask", "risks impact evidence problem"),
    "briefing": ("opening context evidence impact risks recommendation next_steps", "risks impact recommendation context"),
    "training": ("opening context solution example practice risks recap", "risks context example solution"),
}


def roles(arc, count):
    spine, optional = ARCS[arc]
    result = spine.split()
    if count <= 2:
        return ["opening", result[-1]][:count]
    for name in optional.split():
        if len(result) <= count:
            break
        result.remove(name)
    extra = count - len(result)
    if extra:
        cycle = ["detail", "example", "evidence", "impact"]
        result[3:3] = [cycle[i % len(cycle)] for i in range(extra)]
    return result


def timings(story, names):
    """Round cumulative boundaries so that the time budget is exact."""
    total = story.duration_minutes * 60
    weights = [ROLES[name][1] for name in names]
    if len(names) > total:
        raise ValueError("Increase duration_minutes to allow at least one second per slide.")
    elapsed = used = 0
    weight_total = sum(weights)
    reserve = int(total * min(weights, default=1) < weight_total)
    result = []
    for weight in weights:
        used += weight
        end = reserve * (len(result)+1) + round((total - reserve * len(names)) * used / weight_total)
        result.append((elapsed, end - elapsed))
        elapsed = end
    return result


def plan_story(story, count):
    names = roles(story.arc, count)
    pages = []
    for i, (name, (start, seconds)) in enumerate(zip(names, timings(story, names)), 1):
        content, _, de, en = ROLES[name]
        pages.append({"slide": i, "role": name, "question": de if story.language == "de" else en,
                      "suggested_content": content, "start_seconds": start, "seconds": seconds})
    return {"story": story.model_dump(), "outline": pages,
            "guidance": "Answer each question for this audience in a concise factual title. Use only supported facts. "
                        "Write speaker notes that explain the evidence and lead to the next point. "
                        "Suggestions are content ideas, not slide kind values."}


GENERIC = {"umsatz", "entwicklung", "ergebnisse", "zahlen", "kennzahlen", "daten", "fazit", "ausblick",
           "überblick", "analyse", "absatz", "ergebnis", "overview", "summary", "results", "metrics",
           "sales", "revenue", "data", "analysis", "conclusion", "outlook", "kpi", "kpis"}


def _value(value, german):
    text = str(value).removesuffix(".0")
    return text.replace(".", ",") if german else text


def _facts(slide, german):
    if slide.chart and len(slide.chart.series) == 1:
        series = slide.chart.series[0]
        categories = slide.chart.categories
        points = [f"{category} {_value(value, german)}" for category, value in zip(categories, series.values)]
        if len(points) > 2:
            points = [points[0], points[-1]]
        return series.name + "  ·  " + " / ".join(points)
    if slide.kind == "kpi" and len(slide.items) == 1:
        item = slide.items[0]
        return f"{item.label}  ·  {item.value}"
    return ""


def prepare_story(slides, story):
    if sum(s.kind not in ("agenda", "section") for s in slides) < 2:
        raise ValueError("Provide at least two slides besides agendas and section dividers for a story.")
    # Keep index positions stable for agenda links and explicit template assignments.
    prepared = []
    for slide in slides:
        if slide.kind in ("section", "agenda") and (slide.story_role or slide.takeaway):
            raise ValueError("Set the agenda or section title directly and omit story_role.")
        title = slide.takeaway or slide.title
        if not slide.takeaway and title.strip().casefold() in GENERIC:
            fact = _facts(slide, story.language == "de")
            if fact and len(fact) <= 80:
                title = fact
        prepared.append(slide.model_copy(update={"title": title}))
    return prepared


def _cue(slide, story, name, following, seconds):
    de = story.language == "de"
    question = ROLES[name][2 if de else 3]
    lines = [f"{seconds} s  ·  {question}"]
    if name == "opening":
        lines.append(("Ziel für " if de else "Goal for ") + story.audience + " – " + story.goal)
    else:
        lines.append(slide.title)
    fact = _facts(slide, de)
    if fact and fact not in slide.title:
        lines.append(fact)
    elif slide.items:
        lines.extend(" – ".join(v for v in (i.label, i.value, i.text) if v) for i in slide.items[:3])
    elif slide.bullets:
        lines.extend(slide.bullets[:3])
    elif slide.text:
        lines.append(slide.text)
    elif slide.table:
        lines.append(("Spalten vergleichen – " if de else "Compare columns – ") + " / ".join(slide.table.headers))
    elif slide.chart:
        lines.append(("Vergleichen – " if de else "Compare – ") + " / ".join(s.name for s in slide.chart.series))
    elif slide.subtitle:
        lines.append(slide.subtitle)
    if following:
        lines.append(("Weiter zu „" + following.title + "“") if de else ("Next – " + following.title))
    else:
        lines.append(("Zum Abschluss – " if de else "Close with – ") + story.goal)
    return "\n\n".join(lines)


def apply_story(pages, origins, story):
    """Allocate time after pagination. A continuation inherits the original narrative role."""
    content = list(dict.fromkeys(i for i, p in zip(origins, pages) if p.kind not in ("agenda", "section")))
    assigned = dict(zip(content, roles(story.arc, len(content))))
    names = [p.story_role or assigned.get(i, p.kind) for i, p in zip(origins, pages)]
    schedule = timings(story, names)
    report = {"arc": story.arc, "duration_seconds": story.duration_minutes * 60, "slides": [], "warnings": []}
    seen = set()
    for i, (page, role, (start, seconds)) in enumerate(zip(pages, names, schedule)):
        following = pages[i+1] if i+1 < len(pages) else None
        generated = story.speaker_notes and not page.notes.strip()
        if generated:
            page.notes = _cue(page, story, role, following, seconds)
        record = {"slide": i+1, "input_slide": origins[i], "role": role, "start_seconds": start,
                  "seconds": seconds, "notes": "generated" if generated else "provided" if page.notes else "none"}
        report["slides"].append(record)
        key = " ".join(page.title.casefold().split())
        for condition, code in ((key in seen, "repeated_title"), (key in GENERIC, "generic_title"),
                                (len(page.title) > 85, "long_title"), (seconds < 10, "short_slot"),
                                (len(page.notes.split()) > seconds * 2.5, "long_notes")):
            if condition:
                report["warnings"].append({"code": code, "slide": i+1})
        seen.add(key)
    return report


def record_layout(report, index, name):
    records = report["slides"]
    records[index]["layout"] = name
    if index >= 2 and all(r["layout"] == name for r in records[index-2:index+1]):
        report["warnings"].append({"code": "repeated_layout", "slide": index+1})
