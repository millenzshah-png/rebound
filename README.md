# Rebound

Rebound is a project to build basketball half courts out of recycled-plastic tiles on vacant city land, in neighborhoods where the nearest public hoop is miles away. One 50 x 42 ft court is planned at about $30,000, with the first site in Huntington, West Virginia. This repo holds the project website, a detailed build spec page, a short animated title card, and the pitch deck. Rebound is at the proposal stage; no court has been built yet.

## What's here

| Path | What it holds |
| --- | --- |
| `web/site/` | The main Rebound page: the problem, the method, the first site, and what the project needs |
| `web/build-spec/` | Build spec page: court plan, ground cross-section, tile system, site layout, build sequence and budget |
| `web/opening/` | A short animated title card (a basketball drawn in dots); click to replay |
| `pitch-deck/Rebound_Pitch_Deck_Oct2026.pptx` | The 13-slide pitch deck (October 2026) |
| `pitch-deck/build_deck.js` | Script that generates the deck with PptxGenJS |
| `pitch-deck/package.json` | Node dependencies for the deck script |
| `pitch-deck/canva-v1/slides/` | Slide images from an earlier Canva version of the deck |
| `pitch-deck/canva-v1/contact-sheets/` | The same Canva slides laid out on overview sheets |

## How to use

- Open `web/site/index.html` in a browser. It links to the build spec page. `web/opening/index.html` opens on its own. The pages load fonts from Google Fonts, so they look best online.
- Open the deck in PowerPoint, Keynote or Google Slides.
- To rebuild the deck: run `npm install` in `pitch-deck/`, then `node build_deck.js`. The script also loads an `apply_theme.js` helper from the folder named in the `PPTX_SKILL` environment variable. That helper is not in this repo, so remove the `applyTheme` lines to build without it.

Contact details, the school name and the home town were removed from these files before publishing and show as "[removed]".

Built with Claude.
