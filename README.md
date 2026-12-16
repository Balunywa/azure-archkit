# Azure archkit

A reusable Python drawing framework based on your supplied archkit conventions.
Build Azure architecture slides from editable PowerPoint shapes, text, arrows,
containers and numbered steps, rather than flattening diagrams into screenshots.
Service icons remain embedded PNG images; they are not editable vector shapes.

## Setup and run

Requires Python 3.10 or later. Run from the repository root in PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e .
.\.venv\Scripts\python.exe .\examples\azure_web_app.py
```

The example writes `output\azure-web-app.pptx`. It runs without icons, explicitly
reporting every missing file and using gray placeholders instead of fake logos.
Use `--icons C:\path\to\icons --output output\my-diagram.pptx` to choose paths.
An exit status of 1 means layout problems were found; the deck is still saved
for inspection. Missing icons and crossing advisories are reported separately
and do not change that status.

Download icons from the official [Azure architecture icons page](https://learn.microsoft.com/azure/architecture/icons/)
and follow Microsoft's usage terms. This repository does not redistribute them.
Export the relevant icons to PNG and place them in your icons directory using
these exact names (the API takes the name without `.png`):

| Example element | PNG file |
|---|---|
| Client | `Users.png` |
| Application Gateway | `Application-Gateways.png` |
| App Service | `App-Services.png` |
| Azure SQL | `SQL-Database.png` |
| Key Vault | `Key-Vaults.png` |
| Azure Monitor | `Monitor.png` |

## Use the same frame for new diagrams

```python
from archkit import Deck

deck = Deck("Azure architecture | Your project", icons="icons")
sheet = deck.sheet(
    "Azure reference architecture",
    "Application data flow",
    "A concise explanation of what this drawing shows",
    "1. The application calls the database using its configured permissions.",
)
sheet.box("sub", "subscription", 1, 1.5, 11, 4.8, title="Subscription")
sheet.node("app", "App-Services", 3, 3, "App Service")
sheet.node("db", "SQL-Database", 9, 3, "Azure SQL")
sheet.flow("app", "db", label="Query", both=True, n=1)
problems = deck.save("application.pptx")
```

All positions are **inches** on a **13.333 x 7.5** slide. Keep drawing elements
inside `x=0.42..12.91`, `y=1.0..6.74`. The frame adds a kicker, title, subtitle,
legend, footer and slide number. Use additional `deck.sheet(...)` calls for more
slides. `save()` rebuilds slides and diagnostics, so saving twice does not
duplicate slides. Make persistent changes through the Sheet API, not directly
to `deck.prs`, which is replaced on save.

The default typography is Segoe UI / Segoe UI Semibold, Azure blue `0078D4`,
and 10.5 pt node text. Segoe UI, Arial and DejaVu Sans are tried for text
measurement, followed by an approximate width estimate. PowerPoint may
substitute fonts on machines without Segoe UI; always visually review output.

## Drawing API

| Method | Purpose |
|---|---|
| `deck.sheet(kicker, title, subtitle, notes, size=10.5)` | Create a slide definition with speaker notes |
| `sheet.box(id, style, x, y, w, h, title="", note="", icon=None)` | Add a container |
| `sheet.node(id, icon, cx, cy, name, caption="", side=None, optional=False)` | Center an icon and label; `name` can be a list of lines |
| `sheet.flow(src, dst, kind="data", both=False, label="", n=None, turn_x=None, turn_y=None, via=None, shift=0)` | Add a flow between node or box ids |
| `sheet.step(n, x, y)` | Place a standalone step marker |
| `deck.save(path)` | Save and return slide-prefixed layout problems |

Element ids must be unique across boxes and nodes. Flow endpoints may be
declared later but must exist when saving. `side="l"` or `"r"` puts a node's
label beside its icon. `optional=True` adds a dashed enclosure.

| Container style | Meaning and appearance |
|---|---|
| `stage` | Light-gray stage, blue dashed edge, title above |
| `zone` | Platform, tenant or region, blue dotted edge |
| `subscription` | Pale-blue fill with blue outline |
| `boundary` | Network, resource group or application, gray outline |
| `guard` | Policy or security boundary, red dashed edge |
| `bar` | Shared-services bar |
| `optional` | Optional container, gray dashed edge |

Flow kinds: `data` is solid, `optional` is dashed for optional/control/diagnostic
paths, and `identity` is dotted for identity/permission relationships.
`both=True` adds arrowheads at both ends. Numbered flows get a blue step circle;
explain each number in speaker notes.

Aligned ports produce a straight line. Otherwise the router uses right-angle
segments. Set **one** of `turn_x`, `turn_y`, or `via` to guide a route around
obstacles. `via=[(x, y), ...]` specifies exact corners: line up the first and last
points with the endpoint centers or valid offset ports. `shift` is an offset in
`[-0.12, 0.12]`, or a `(start, end)` pair. With `via`, move the corner points
instead of supplying `shift`. The router does not automatically avoid obstacles.

## Diagnostics and limitations

`save()` prints layout problems and returns them as strings. Each sheet also
exposes `bad` (layout), `missing` (icon paths) and `crossed` (wire-crossing
advisories). Checks cover drawing bounds, overlapping nodes, container edges,
title collisions, slanted/short/overlapping wires, wires through unrelated
nodes, crowded labels/steps, legend overflow and node text below 8 pt.
Unknown styles, duplicate ids, invalid geometry and unresolved endpoints raise
`ValueError`; image-reading and filesystem errors propagate.

These are geometric heuristics, not a PowerPoint rendering engine or Azure
architecture/security validation. They do not prove all text fits or that every
label is collision-free. Review the saved file in PowerPoint, provide missing
official icons, and split dense diagrams instead of making them unreadable.
Routed arrows are editable freeform polylines, not dynamically attached
connectors; moving a service in PowerPoint does not reroute its arrows.

The example is conceptual, not deployed infrastructure. Its resource group
boundary does not represent a VNet. Real network isolation, private endpoints,
DNS, identities and policies require separate design.

Repository Copilot instructions establish these conventions for subsequent
Azure diagram work **in this repository**. This does not change settings in
other repositories or globally.

## Development

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Tests use temporary files and synthetic test images, not Microsoft logos.
Generated presentations are excluded from Git.
