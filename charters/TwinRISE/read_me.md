# TwinRISE charter

- **Formats:** `TwinRISE-pptx`, `TwinRISE-beamer`, `TwinRISE-revealjs`
- **Source:** TwinRISE Brand System (communication team, December 2026, https://brands.benjung.com/twinrise): Aurora palette, Schibsted Grotesk, logo rules.
- **Template:** `TwinRISE-template.pptx`, the designer's PowerPoint template, unmodified. It works as a plain PowerPoint template too.

## Look

- Indigo title and section slides with the node network, white content slides, as in the designer's template.
- Logo top left on title and closing slides, symbol on the other slides; EU emblem bottom left.
- Titles 28 pt and body 16 pt on the 720 x 405 pt slide (the template's sizes).
- Sunrise orange (#DF6D1D) for accents on white, light orange (#F7AC6F) on indigo.

## Build-time edits (`charter.yml`)

- Layout names aliased to pandoc's: TR Title, TR Section, TR Content, TR Title only.
- Two Content, Comparison and Content with Caption cloned from TR Content.
- The designer's text boxes typed as the placeholders pandoc fills; the footer text box becomes the footer placeholder, in indigo 60.
- Title-slide title in white, on the bottom of its box; title-slide label in light orange.

## Rebuild

```sh
uv run ../../tools/charter.py build .
```

Install the fonts in `fonts/` first: PowerPoint draws the backgrounds with them.

## Files

- `charter.yml`, `_brand.yml`: charter config, colours and fonts
- `assets/`: master logos from the Brand System (colour on light and on dark, symbol)
- `fonts/`: Schibsted Grotesk Regular, Bold, Italic, Bold Italic, cut from the Google Fonts variable font (SIL Open Font License 1.1)
- `build/`: generated
