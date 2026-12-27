"""Check the #1748 bottom-legend seat rule against its native measurements.

Run from anywhere with no arguments; exits non-zero when a key centre is more
than 0.004pt, a key height 0.004pt or a label baseline 0.4pt off its native row.
"""

import json
import math
import sys
from pathlib import Path

KEY_PAD, KEY_CENTRE_SHARE, KEY_HEIGHT_SHARE, LABEL_RISE = 9.0, 0.495, 0.45, 0.73

data = json.loads(Path(__file__).with_name("native-legend-rows.json").read_text())
worst = {"key centre": 0.0, "key height": 0.0, "label baseline": 0.0}
rises: dict[str, list[float]] = {}
for face, size, key_top, key_bottom, baseline in data["rows"]:
    ascent, descent = (value / 2048 for value in data["line_box_per_2048"][face])
    line_box = (ascent + descent) * size
    centre = KEY_PAD + KEY_CENTRE_SHARE * line_box
    rounded_ascent = math.floor(ascent * size + 0.5)
    label_top = centre + line_box / 2 + LABEL_RISE
    worst["key centre"] = max(worst["key centre"], abs(centre - (key_top + key_bottom) / 2))
    worst["key height"] = max(
        worst["key height"], abs(KEY_HEIGHT_SHARE * line_box - (key_top - key_bottom))
    )
    worst["label baseline"] = max(
        worst["label baseline"], abs(label_top - rounded_ascent - baseline)
    )
    rises.setdefault(face, []).append(baseline + rounded_ascent - centre - line_box / 2)
for face, values in sorted(rises.items(), key=lambda item: sum(item[1]) / len(item[1])):
    print(f"{face:18} {len(values):2} sizes, rise {min(values):.3f} to {max(values):.3f}pt")
print(len(data["rows"]), "rows, worst distances:", {k: round(v, 4) for k, v in worst.items()})
sys.exit(worst["key centre"] > 0.004 or worst["key height"] > 0.004 or worst["label baseline"] > 0.4)
