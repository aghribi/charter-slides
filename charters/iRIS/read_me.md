# iRIS charter

- **Formats:** `iRIS-pptx`, `iRIS-beamer`, `iRIS-revealjs`
- **Template:** `iRIS-ppt-template-v1.0.pptx`, the project's official PowerPoint template (author C. Welsch), kept as issued.
- **Look:** navy title and section slides with a green-to-blue rail, the iRIS logo on a paper pill, the EU emblem and funding statement on the title slide; paper content slides with a short green tab under the title. Applied at build time by `restyle:` in `charter.yml`.

## Rebuild

```sh
uv run ../../tools/charter.py build .
```

## Charter facts

- Colours and fonts are set on the template's master and layouts. Its theme is the stock Office one (Aptos, accent `156082`): ignore it.
- Blue `#0055A5` for text, title slide title `#1F679E`. Greens `#DDF0BD`, `#9DD493`, `#5DB869`.
- Titles Arial Nova Cond, body Arial. Arial Nova Cond ships with Microsoft 365 only: the web slides use Archivo Narrow, the PDF Arial Narrow.
- Layout names do not match what they draw: "Blank-green" is white, "Blank-white" is green. See `build/layouts.pdf`.
- Grant agreement No. 101275935 in the funding statement.

## Files

- `charter.yml`: roles, aliases, restyle
- `_brand.yml`: colours, fonts, logo
- `iris_logo.png`, `iris_watermark.png`: taken from the template layouts
- `build/`: generated
