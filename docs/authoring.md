# Writing slides

A deck is one file, `slides.qmd`: a header between `---` lines, then Markdown.
The starter deck (`tools/starter/slides.qmd`) uses every block below; copy from it.

## Header

```yaml
---
eyebrow: "Work package 2"          # optional small label above the title
title: "Title of the talk"
subtitle: "One line"
author: "A. Name (Institute)"
institute: "Event, date"
footer: "A. Name / Event, place, date"   # required: fills the footer in all three formats
duration: 20                       # minutes, checked by the lint
lang: en                           # fr gives "Sommaire" instead of "Contents"
contents: false                    # optional: no generated contents slide (organiser-imposed order)
format:
  TwinRISE-pptx: default           # iRIS-pptx for an iRIS deck, and so on
  TwinRISE-beamer: default
  TwinRISE-revealjs: default
---
```

## Slides

| Markup | Slide |
|---|---|
| `# Part name` | section divider (dark) |
| `## Slide title` | content slide |
| `## Slide title {.plain}` | content slide on the plain background |
| `## Slide title {.lead}` | first slide of a part, reversed colours: one `.lead` sentence, optionally one photo |
| `## Slide title {.nocontents}` | kept off the contents slide |
| `## Slide title {.noembed}` | left out of the `embed` render (a host page that shows only part of the deck) |

The contents slide after the title is generated from the `#` and `##` headings: never write one.

One block per slide: a list, a table, a figure, or one of the blocks below.
Details that do not fit go in the speaker notes.

## Building blocks

Blocks open with `:::` and a class, and close with `:::`.
A block inside a block uses one more colon on the outer one, or nests `:::` pairs as below.

**Key sentence**

```markdown
::: {.lead}
One sentence that carries the slide.
:::
```

**Cards** (at most 4, about 15 words each; the first line is the card title)

```markdown
::: {.cards}
::: {.card icon="database"}
Data

Shared, documented, reusable.
:::
::: {.card .accent}
The odd one

Shown in the accent colour.
:::
:::
```

`icon=` takes any [lucide](https://lucide.dev/icons) icon name.

**Number tiles** (at most 4)

```markdown
::: {.tiles}
::: {.tile}
[160]{.num}
participants
:::
:::
```

**Steps** (at most 4, joined by arrows; `.build` shows them one click at a time)

```markdown
::: {.steps .build}
::: {.step}
Collect
:::
::: {.step}
Train
:::
:::
```

**Timeline** (months on the axis; ids starting `MS` are milestones; at most 14 events)

```markdown
::: {.timeline months=48 now=6}
- M6 D2.1 Data plan
- M12 MS1 First model
- M24 D2.2 Validation report
:::
```

**Message band** at the bottom of a slide, after the last point

```markdown
::: {.takeaway}
The one thing to remember.
:::
```

With `point=3`, the band comes with the third point of the `.sync` above it instead.

**Points with a figure each** (one line per point; each click shows the next point and its figure)

```markdown
::: {.sync}
::: {.point fig="figures/a.png" credit="Source: ..."}
**Label**: one line
:::
::: {.point fig="figures/b.png"}
**Label**: one line
:::
:::
```

**Two columns**

```markdown
:::: {.columns}
::: {.column}
Left: text, a list or one image.
:::
::: {.column}
Right.
:::
::::
```

**Small label** `[T2.3]{.tag}`, **credit line** `[Source: ...]{.credit}`.

**Diagram**: a YAML file of boxes and arrows, drawn step by step in all three formats.

```markdown
::: {.diagram src="figures/flow.yml"}
:::
```

The starter's `figures/flow.yml` is an example; every element is listed at the top of `tools/diagram.py`.

## Figures

```markdown
![Source: Author et al. (2025)](figures/plot.png)
```

- Put figures in `figures/`. The caption shows as a small credit.
- A figure must be readable at its size on the slide: axis labels, units, no tiny text.
- One figure per slide, never the same figure on two slides.
- In PowerPoint a column holds one image and no text under it: merge two images into one file if needed.

## Tables

At most 4 columns, 7 rows, about 10 words per cell. No text after a table on the same slide.

## Links

Links go in a `links.yml` next to `slides.qmd`, never in the slide text.
They show as a row of clickable links at the bottom of the slide, in all three formats.

```yaml
Slide title as written after ##:
  - [web, Project website, https://example.org]
  - [paper, "Author et al., Journal 27 (2024)", https://doi.org/...]
  - [github, org/repo, https://github.com/org/repo]
  - [data, Dataset, https://doi.org/...]
  - [info, More information, https://...]
  - [ref, "Speaker, Workshop (2026)", https://...]
```

## Speaker notes

```markdown
::: {.notes}
What to say. Shown in PowerPoint's notes and in the web presenter view.
:::
```

## Check before rendering

```sh
uv run _extensions/TwinRISE/tools/check_deck.py slides.qmd
```

It flags leftovers (`TODO`, `[PLACEHOLDER]`), missing figures or footer, too many slides for `duration`, and dense slides.
Exit code 1 means a blocking issue.

## Present

- **PowerPoint**: open `build/slides.pptx`. It is a normal PowerPoint file: edit freely, but edits are lost at the next render.
- **PDF**: `build/slides.pdf`, one page per click step.
- **Web**: open `build/slides.html` in a browser.
  Keys: `f` full screen, `s` speaker view with notes, `m` menu, `c` draw on the slide, `b` whiteboard, `q` laser pointer, `?` all keys.
- A PDF of the web slides (needs Node.js and Google Chrome):
  `npx -y decktape@3 reveal --size 1600x900 build/slides.html build/slides_web.pdf`
