# charter-slides

One `slides.qmd` text file, three outputs in a project's graphical charter:

- `slides.pptx` (PowerPoint, editable)
- `slides.pdf` (Beamer, LaTeX)
- `slides.html` (web slides, revealjs)

Charters included: **iRIS** and **TwinRISE**.
Built on [Quarto](https://quarto.org).

## Install

Four tools, once per computer.

| Tool | Used for | macOS | Windows | Linux (Debian, Ubuntu) |
|---|---|---|---|---|
| Quarto | rendering | `brew install --cask quarto` | `winget install --id Posit.Quarto --exact` | `.deb` from [quarto.org](https://quarto.org/docs/get-started/) |
| uv | Python steps | `brew install uv` | `winget install --id astral-sh.uv --exact` | `curl -LsSf https://astral.sh/uv/install.sh \| sh` |
| TinyTeX | the PDF | `quarto install tinytex` | `quarto install tinytex` | `quarto install tinytex` |
| rsvg-convert | diagrams, icons | `brew install librsvg` | `choco install rsvg-convert` (see note) | `sudo apt install librsvg2-bin` |

Then the fonts of the charter you use:

- **TwinRISE:** install every `.ttf` in [`charters/TwinRISE/fonts/`](charters/TwinRISE/fonts) (double-click, Install).
- **iRIS:** Arial, plus Arial Nova Cond for PowerPoint (ships with Microsoft 365).

Get this repository:

```sh
git clone https://github.com/aghribi/charter-slides.git
```

or download the ZIP from the green **Code** button on GitHub.

Check the install:

```sh
quarto check
uv --version
rsvg-convert --version
```

**Windows note.** `choco` needs [Chocolatey](https://chocolatey.org/install).
Its rsvg-convert package is an old build (2.40); it has not been tested with this repository.
Without rsvg-convert, decks render as long as they have no `.diagram`, no `icon=` and no SVG figure.

## Make a deck

From the repository folder:

```sh
uv run tools/charter.py deck charters/TwinRISE ../my-talk
cd ../my-talk
quarto render slides.qmd
```

- The first command creates `my-talk/` with a starter `slides.qmd`, its figures and the charter.
  Use `charters/iRIS` for an iRIS deck.
- The render writes `build/slides.pptx`, `build/slides.pdf` and `build/slides.html`.
- One format only: `quarto render slides.qmd --to TwinRISE-pptx` (or `-beamer`, `-revealjs`).
- Live preview of the web slides while editing: `quarto preview slides.qmd --to TwinRISE-revealjs`.

The deck folder is self-contained: copy or zip it, it renders on any computer with the four tools.
To share the web slides, share the whole `build/` folder (the HTML needs `slides_files/` and `_extensions/`).

Open the starter deck in all three formats before writing: it shows each building block.

## Write slides

[docs/authoring.md](docs/authoring.md): headings, building blocks (cards, tiles, steps, timeline, diagrams), two columns, figures, links, speaker notes, the lint, presenting.

## Update a deck after a charter change

```sh
git pull
uv run tools/charter.py deck charters/TwinRISE ../my-talk
```

This refreshes the charter inside the deck and keeps `slides.qmd`.

## Maintain a charter

[docs/charters.md](docs/charters.md): how a charter is built from the project's PowerPoint template, and how to add a project.
Rebuilding a charter needs PowerPoint on macOS; writing decks does not.

## Layout

```
tools/              render steps, filters, styles, starter deck
charters/iRIS/      template, brand file, built extension (build/)
charters/TwinRISE/  template generator, fonts, logo, built extension (build/)
docs/               authoring and charter guides
```

## Licences

- Code (`tools/`): MIT, see [LICENSE](LICENSE).
- Charters: logos and templates belong to the iRIS and TwinRISE projects; use them for project communication only.
  The EU emblem follows the [EU emblem rules](https://commission.europa.eu/funding-tenders/managing-your-project/communicating-and-raising-eu-visibility_en).
- Fonts in `charters/TwinRISE/fonts/`: SIL Open Font License 1.1 (licence files alongside).
- Vendored: revealjs pointer plugin ([quarto-ext/pointer](https://github.com/quarto-ext/pointer), MIT); icons from [lucide](https://lucide.dev) (ISC) and [Simple Icons](https://simpleicons.org) (CC0).
