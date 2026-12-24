# charter-slides

One `slides.qmd` text file, three outputs in a project's graphical charter:

- `slides.pptx` (PowerPoint, editable)
- `slides.pdf` (Beamer, LaTeX)
- `slides.html` (web slides, revealjs)

Charters live with their project, in the `slides/` folder of its brand repository:
**TwinRISE** ([twinrise.brand](https://github.com/artifact-network/twinrise.brand)) and **iRIS** ([iris.brand](https://github.com/artifact-network/iris.brand)).
Built on [Quarto](https://quarto.org).

## Install

Three tools, once per computer, and one optional.

| Tool | Used for | macOS | Windows | Linux (Debian, Ubuntu) |
|---|---|---|---|---|
| Quarto | rendering | `brew install --cask quarto` | `winget install --id Posit.Quarto --exact` | `.deb` from [quarto.org](https://quarto.org/docs/get-started/) |
| uv | Python steps | `brew install uv` | `winget install --id astral-sh.uv --exact` | `curl -LsSf https://astral.sh/uv/install.sh \| sh` |
| TinyTeX | the PDF | `quarto install tinytex` | `quarto install tinytex` | `quarto install tinytex` |
| rsvg-convert (optional) | vector diagrams in the PDF | `brew install librsvg` | skip it | `sudo apt install librsvg2-bin` |

Then the fonts of the charter you use:

- **TwinRISE:** Schibsted Grotesk, the `.ttf` files of `fonts/` in the TwinRISE brand kit release archive (double-click, Install).
- **iRIS:** Arial, plus Arial Nova Cond for PowerPoint (ships with Microsoft 365).

Get this repository and the brand repository of your project:

```sh
git clone https://github.com/aghribi/charter-slides.git
git clone https://github.com/artifact-network/twinrise.brand.git twinrise-brand   # or https://github.com/artifact-network/iris.brand.git iris-brand
```

or download the ZIPs from the green **Code** button on GitHub.

Check the install:

```sh
quarto check
uv --version
```

Without rsvg-convert, diagrams and icons are drawn by a Python package that uv fetches on its own; diagrams in the PDF are then high-resolution images instead of vector drawings.

## Make a deck

From the repository folder:

```sh
uv run tools/charter.py deck ../twinrise-brand/slides ../my-talk
cd ../my-talk
quarto render slides.qmd
```

- The first command creates `my-talk/` with a starter `slides.qmd`, its figures and the charter.
  Use `../iris-brand/slides` for an iRIS deck.
- The render writes `build/slides.pptx`, `build/slides.pdf` and `build/slides.html`.
- One format only: `quarto render slides.qmd --to TwinRISE-pptx` (or `-beamer`, `-revealjs`).
- Live preview of the web slides while editing: `quarto preview slides.qmd --to TwinRISE-revealjs`.

The deck folder is self-contained: copy or zip it, it renders on any computer with the three tools.
To share the web slides, share the whole `build/` folder (the HTML needs `slides_files/` and `_extensions/`).
One HTML file with everything inside (for a website, Indico or a mail):
`quarto render slides.qmd --profile single --to TwinRISE-revealjs --output slides_single.html`.
It has no chalkboard (Quarto refuses it in a single file); the pointer stays.
The same file for a page with its own frame, such as the TwinRISE intranet meeting screen:
`quarto render slides.qmd --profile embed --to TwinRISE-revealjs --output slides_embed.html`.
It has no title slide, charter backgrounds or footer, and a transparent ground;
slides marked `## Slide title {.noembed}` are left out.
PDF of the web slides: `npx -y decktape@3 reveal --pause 3000 --size 1600x900 slides_single.html slides.pdf`
(the pause lets the entrance animations finish).

Open the starter deck in all three formats before writing: it shows each building block.

## Write slides

[docs/authoring.md](docs/authoring.md): headings, building blocks (cards, tiles, steps, timeline, diagrams), two columns, figures, links, speaker notes, the lint, presenting.

## Update a deck after a charter change

```sh
git -C ../twinrise-brand pull
uv run tools/charter.py deck ../twinrise-brand/slides ../my-talk
```

This refreshes the charter inside the deck and keeps `slides.qmd`.

## Maintain a charter

[docs/charters.md](docs/charters.md): how a charter is built from the project's PowerPoint template, and how to add a project.
Rebuilding a charter needs PowerPoint on macOS; writing decks does not.

## Layout

```
tools/   render steps, filters, styles, starter deck
docs/    authoring and charter guides
```

## Licences

- Code (`tools/`): MIT, see [LICENSE](LICENSE).
- Vendored: revealjs pointer plugin ([quarto-ext/pointer](https://github.com/quarto-ext/pointer), MIT); icons from [lucide](https://lucide.dev) (ISC) and [Simple Icons](https://simpleicons.org) (CC0).
