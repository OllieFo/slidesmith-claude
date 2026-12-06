# SlideSmith for Claude

A Claude plugin that puts SlideSmith charts in PowerPoint decks. Claude asks the SlideSmith connector for the charts, the SlideSmith server draws them, and a small script in the skill writes the pictures into the .pptx file. Each chart is a finished picture that anybody can see, and it opens in the SlideSmith editor to be edited.

It covers PowerPoint files, through a script that writes the charts into the file, and Google Slides decks, through a Google Slides connector (`skills/slidesmith-charts/reference/google-slides.md`; not yet tried against a real deck).

## What is in the repository

| Path | What it is |
| --- | --- |
| `.claude-plugin/plugin.json` | The plugin manifest |
| `.claude-plugin/marketplace.json` | Lets this repository be added as a marketplace |
| `.mcp.json` | The connector: `https://api.useslidesmith.com/mcp` |
| `skills/slidesmith-charts/SKILL.md` | When and how Claude uses SlideSmith for a chart |
| `skills/slidesmith-charts/scripts/place_charts.py` | Lists the reserved boxes of a deck and writes the pictures into it |
| `tests/` | The tests of the script |

The script lives in the skill's folder because a top-level `bin/` folder stops Claude chat and Cowork from installing a plugin.

## Install

You need a SlideSmith account with a trial or a subscription. The connector asks you to sign in with it.

- Claude Code: run `claude plugin marketplace add` with the address of this repository, then `claude plugin install slidesmith@slidesmith-plugins`. For a local copy, give the folder instead of the address.
- Claude chat and Cowork: open your plugins page, choose Add, then Add marketplace, and give the address of this repository. Or zip this folder and choose Add, then Upload plugin. Then open the plugin's page and connect SlideSmith under Connectors.
- Network: the script downloads the charts from `api.useslidesmith.com`. In Cowork, allow that website under Settings, Capabilities, Allowed websites. On a Team or Enterprise plan, the owner adds it in the organisation's Capabilities settings. In Claude Code, approve the address when asked.

Requirements on the machine that runs the script: Python 3.9 or later and the package python-pptx (`python3 -m pip install python-pptx`).

## Use the script by hand

```
python3 skills/slidesmith-charts/scripts/place_charts.py boxes DECK.pptx
python3 skills/slidesmith-charts/scripts/place_charts.py place DECK.pptx --bundle ADDRESS --out OUT.pptx
```

A reserved box is a shape named `slidesmith:` followed by a ref. The bundle address is the one the connector answers. It can also be a folder that holds `manifest.json` and the numbered PNG files. The script downloads only from `https://api.useslidesmith.com/` and from loopback addresses, and it never changes the deck when a step fails.

## Run the tests

```
python3 -m venv .venv
.venv/bin/python -m pip install python-pptx pytest Pillow
.venv/bin/python -m pytest tests
```

The test that opens the result in LibreOffice is skipped when `soffice` is not installed. To check the packaging, run `claude plugin validate .` in this folder.

## Licence

No licence has been chosen yet. The owner decides it before this repository is made public, and adds a `LICENSE` file or a `license` field in `.claude-plugin/plugin.json`. Until then all rights are reserved.
