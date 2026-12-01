# TwinRISE charter

- **Formats:** `TwinRISE-pptx`, `TwinRISE-beamer`, `TwinRISE-revealjs`
- **Source:** TwinRISE graphic charter v1.0 (WP6 brand kit, September 2026): colours, fonts, logo, layout rules.
- **Template:** `TwinRISE-template.pptx`, written by `make_template.py` (TwinRISE has no official PowerPoint template). It also works as a plain PowerPoint template.

## Look

- Dark (Ink) title and section slides, light (Paper) content slides, as the charter asks for openers and highlights.
- Symbol + `TWIN RISE` wordmark top left on every slide, Space Mono Bold.
- Green kicker rule above each title; titles Montserrat ExtraBold, body Open Sans.
- Footer left and page number right in Space Mono.
- Title slide: large symbol right, EU emblem (official negative version) with the funding statement, grant agreement No. 101287548.

## Deviation from the charter

- Body text is 16 pt on the 960 x 540 pt slide (32 px at 1920 px). The charter gives 22 to 27 px; at that size the text in cards and steps is too small on a projector.

## Rebuild

```sh
uv run make_template.py
uv run ../../tools/charter.py build .
```

Install the fonts in `fonts/` first: PowerPoint draws the backgrounds with them.

## Files

- `make_template.py`: the template generator (positions and sizes from charter section 06)
- `charter.yml`, `_brand.yml`: charter config, colours and fonts
- `assets/`: logo (from the brand kit), EU emblem (European Commission, "Funded by the European Union", EN horizontal, RGB negative)
- `fonts/`: Montserrat, Open Sans, Space Mono, SIL Open Font License 1.1
- `build/`: generated
