"""Fire ratings as numbers, so that 3HR never matches a 3/4H line style. Same rules as FireRatings.cs."""
import re

_ALONE = r"(?:(?<![A-Z0-9])|(?<=FRR))"  # not the 1 of U411,2 HR
_NUMBER = r"(\d+\s+\d+/\d+|" + _ALONE + r"\d+-\d+/\d+|\d+/\d+|\d+-\d+|" + _ALONE + r"\d,\d+|\d*\.\d+|\d+)"
_WITH_UNIT = re.compile(_NUMBER + r"\s*-?\s*(HOURS|HOUR|HRS|HR|H|MINUTES|MINUTE|MINS|MIN)(?![A-Z])")


def _number(text):
    total = 0.0
    # Some offices write 3-4H and 1-5H, because of characters that file names cannot have.
    if re.match(r"^\d+-\d+$", text):
        first, second = text.split("-")
        text = first + "/" + second if int(first) < int(second) and int(second) in (2, 3, 4) else first + "." + second
    for part in text.replace("-", " ").replace(",", ".").split():  # 1-1/2 and 1,5
        if "/" in part:
            top, bottom = part.split("/")
            if int(bottom) == 0:
                return None
            total += float(top) / float(bottom)
        else:
            total += float(part)
    return total


def hours(text):
    """The rating in hours, or None when the text has none."""
    # 2 - 1/2 HR is two and a half hours. In W-2 - 1/2 HR the 2 belongs to the type of the wall.
    text = re.sub(r"^([\W_]*(?:FRR)?[\W_]*\d+)\s*-\s*(?=\d+/\d)", r"\1 ", (text or "").strip().upper())
    match = _WITH_UNIT.search(text)
    if match:
        value = _number(match.group(1))
        return value / 60.0 if value is not None and match.group(2).startswith("M") else value
    if re.match("^" + _NUMBER + "$", text):
        value = _number(text)
        return value / 60.0 if value is not None and value >= 10 else value
    return None


def find_style(rating, styles):
    """The FRR line style with exactly this rating. styles: name -> style."""
    wanted = hours(rating)
    if wanted is None:
        return None
    for name in sorted(styles):
        if "FRR" in name.upper():
            has = hours(name.upper().split("FRR", 1)[1])
            if has is not None and abs(has - wanted) < 0.01:
                return styles[name]
    return None
