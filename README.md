# SlideSmith for Claude

A Claude plugin that puts SlideSmith charts in PowerPoint and Google Slides decks. Claude asks the SlideSmith connector for the charts, the SlideSmith server draws them, and a small script in the skill writes the pictures into the .pptx file. Each chart is a finished picture that anybody can see, and it opens in the SlideSmith editor to be edited.

It covers PowerPoint files, through a script that writes the charts into the file, and Google Slides decks, through Claude's Google Slides connector (`skills/slidesmith-charts/reference/google-slides.md`).

Where the connector cannot be used (on a company plan, only an Owner of the organisation can add one), the plugin still works: Claude leaves each chart in the deck as a placeholder that holds what was asked for, and SlideSmith draws it when the deck is opened (`skills/slidesmith-charts/reference/without-connector.md`).

## What is in the repository

| Path | What it is |
| --- | --- |
| `.claude-plugin/plugin.json` | The plugin manifest |
| `.claude-plugin/icon.png` | The plugin's icon |
| `.claude-plugin/marketplace.json` | Lets this repository be added as a marketplace |
| `.mcp.json` | The connector: `https://api.useslidesmith.com/mcp` |
| `skills/slidesmith-charts/SKILL.md` | When and how Claude uses SlideSmith for a chart |
| `skills/slidesmith-charts/reference/` | The options of a chart, the steps for a Google Slides deck, and the steps without the connector |
| `skills/slidesmith-charts/scripts/place_charts.py` | Lists the reserved boxes of a deck and writes the pictures into it |
| `tests/` | The tests of the script |

The script lives in the skill's folder because a top-level `bin/` folder stops Claude chat and Cowork from installing a plugin.

## Install

The same steps, with what an Owner does on a company plan, are on https://useslidesmith.com/claude.

You need two things in every Claude app: a SlideSmith account with a trial or a subscription (start one at https://useslidesmith.com), and this plugin, which brings the SlideSmith connector and the skill that tells Claude how to use it.

### Claude chat and the Claude desktop app

1. Open Customize, then Plugins (in the desktop app, Plugins is also in the sidebar; on the web it is claude.ai/customize/plugins).
2. Choose Add, then Add marketplace, and enter `OllieFo/slidesmith-claude`. You do not need a GitHub account.
3. Find SlideSmith in the list of the new marketplace and press Add.
4. Open the plugin's page, go to its Connectors tab and press Connect. A SlideSmith page opens: sign in with your SlideSmith account and press Allow. If Connect is greyed out, your plan is a company plan: an Owner of the organisation adds the connector first (Organization settings, Connectors, a custom connector with the address `https://api.useslidesmith.com/mcp`). Until then the plugin leaves the charts for SlideSmith to draw when you open the deck.
5. Ask Claude for a deck or a chart. For example: "Make me a three-slide PowerPoint on our Q3 sales with a stacked bar chart of revenue by region."

For a Google Slides deck, also connect Claude's Google Slides connector (Customize, Connectors). Claude then inserts the charts into your deck directly and nothing is downloaded.

For a PowerPoint file, Claude runs a small script in its code sandbox that downloads the charts from `api.useslidesmith.com`. If Claude says it cannot reach that address, allow it: on a personal plan, Settings, Capabilities, turn on code execution, then add `api.useslidesmith.com` under Allowed websites (or choose Any website); on a Team or Enterprise plan, an owner adds it under Organization settings, Capabilities, Domain allowlist. The change applies to new conversations.

If you would rather not install the plugin, you can add the connector alone: Customize, Connectors, Add custom connector, with the address `https://api.useslidesmith.com/mcp`. Claude can then make charts, but without the skill it knows less about how to place them.

### Cowork

1. Open Customize, then Plugins, choose Add, then Add marketplace, and enter `OllieFo/slidesmith-claude`, then press Add on SlideSmith.
2. Connect SlideSmith from the plugin's Connectors tab and sign in with your SlideSmith account.
3. Allow the address the charts are downloaded from: on a personal plan, Settings, Capabilities, turn on Use the internet while making files, then Manage next to Allowed websites and add `api.useslidesmith.com` (or choose Any website). On a Team or Enterprise plan an owner adds it under Organization settings, Capabilities, Domain allowlist. Start a new session afterwards.

### Claude Code

In a Claude Code session:

```
/plugin marketplace add OllieFo/slidesmith-claude
/plugin install slidesmith@slidesmith-plugins
```

or from a terminal:

```
claude plugin marketplace add OllieFo/slidesmith-claude
claude plugin install slidesmith@slidesmith-plugins
```

Then sign in: run `/mcp` in a session, pick `slidesmith` and follow the browser steps with your SlideSmith account. Approve `api.useslidesmith.com` when Claude asks to download the charts. The script needs Python 3.9 or later and python-pptx (`python3 -m pip install python-pptx`).

### Updating

Third-party marketplaces are not updated automatically unless you turn it on. In Claude chat and Cowork, open Customize, Plugins and check for updates (or turn on Sync automatically). In Claude Code, run `/plugin marketplace update slidesmith-plugins`, then `claude plugin update slidesmith@slidesmith-plugins`, then `/reload-plugins`.

### Opening a chart to edit it

Every chart is a finished picture that anyone can see. To edit one, open it in SlideSmith: in Google Slides with the SlideSmith extension for Chrome, double-click the chart; in PowerPoint, open the SlideSmith add-in and select the chart's slide. A PowerPoint file uploaded to Google Drive and opened as Google Slides keeps its charts editable too.

### Privacy

Claude sends SlideSmith the data and options of each chart it asks for. The pictures and their details are kept for one hour, then deleted. See https://useslidesmith.com/legal/privacy.

## Use the script by hand

```
python3 skills/slidesmith-charts/scripts/place_charts.py boxes DECK.pptx
python3 skills/slidesmith-charts/scripts/place_charts.py place DECK.pptx --bundle ADDRESS --out OUT.pptx
python3 skills/slidesmith-charts/scripts/place_charts.py pending DECK.pptx --charts CHARTS.json --out OUT.pptx
python3 skills/slidesmith-charts/scripts/place_charts.py pending --charts CHARTS.json
```

A reserved box is a shape named `slidesmith:` followed by a ref. The bundle address is the one the connector answers. It can also be a folder that holds `manifest.json` and the numbered PNG files. The script downloads only from `https://api.useslidesmith.com/` and from loopback addresses, and it never changes the deck when a step fails.

`pending` is for a session without the connector. It downloads nothing: with a deck it writes a stand-in picture in each reserved box, holding the chart as it was asked for; without a deck it prints what to insert in a Google Slides deck. SlideSmith draws the chart when the deck is opened with it.

## Run the tests

```
python3 -m venv .venv
.venv/bin/python -m pip install python-pptx pytest Pillow
.venv/bin/python -m pytest tests
```

The test that opens the result in LibreOffice is skipped when `soffice` is not installed. To check the packaging, run `claude plugin validate .` in this folder.

## Licence

No licence has been chosen yet, so all rights are reserved. You may install the plugin and use it with your SlideSmith account.
