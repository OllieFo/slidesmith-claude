# SlideSmith charts without the connector

Use this when `create_charts` cannot be called: the tool is missing, needs authorization, or answers that the person must sign in. It is also the way out when `place` cannot download a bundle. The charts are still SlideSmith charts. You do not draw them: you leave each one in the deck for SlideSmith to draw.

## What you leave in the deck

For each chart, one picture in the chart's box: a stand-in, a pale panel with a small column glyph. Its alt text carries the chart:

- The title is a tag: `slidesmith-chart-` followed by a new UUID, different for every chart.
- The description is the request text: `ssr.` followed by JSON, `{"v":1,"chart":{...}}`, where the chart is exactly what you would have passed to `create_charts` for it (its `type`, its `table`, its options), without `ref` and without `box`.

When the person opens the deck with SlideSmith, it reads that text, draws the chart in the stand-in's box with the deck's own colours and font, and its save puts the finished pictures in place of the stand-in. Nothing is sent anywhere from here.

Nobody checks the chart before the person opens it, so write it with care:

- Choose the type, the table and the options as `SKILL.md` and `reference/options.md` say. A key they do not list, or an option that does not apply to the type, makes the chart impossible to draw.
- A series or a category named in `lines`, `colors`, `annotations` or `joins` is the exact text of the table.
- Prefer the plain options (`legend`, `labels`, `format`, one annotation). The person can change anything in the editor.
- The stand-in's box is the chart's frame: the bars, the axis and the labels are drawn inside it, and a legend stands just above it. Leave a free band above the box for the legend (about a twentieth of the slide's height) and a small margin on its sides. A pie is drawn in a square.
- You cannot see the chart. Check the slide's layout around the box, not the chart.

## A PowerPoint file

1. Build the deck and leave the named boxes, as in steps 1 and 2 of `SKILL.md` (`slidesmith:` and a ref). SlideSmith takes the deck's theme and font when it draws, so you pass none.
2. Write the charts to a JSON file, as the `charts` list of a `create_charts` call: `[{"ref": "revenue", "type": "bar", "table": [...], "legend": true}, ...]`. A chart needs no `box` here: its box is its rectangle. When the numbers are written with a decimal comma, write `{"numbers": "comma", "charts": [...]}` instead.
3. Run:

   `python3 ${CLAUDE_SKILL_DIR}/scripts/place_charts.py pending DECK.pptx --charts charts.json --out DECK_charts.pptx`

   It needs python-pptx and downloads nothing. It prints one row per chart; a row that is not `ok` says what to fix (a missing box, an option that does not exist).

## A Google Slides deck

1. Decide each chart's box in EMU on its slide, as in `reference/google-slides.md`.
2. Write the same JSON file, each chart with its `box` (`{"x": ..., "y": ..., "w": ..., "h": ...}` in EMU), and run the command without a deck:

   `python3 ${CLAUDE_SKILL_DIR}/scripts/place_charts.py pending --charts charts.json`

   It prints, for each chart, its `tag` and one picture with `url`, `altText`, `xEmu`, `yEmu`, `widthEmu` and `heightEmu`: the same shape as a `create_charts` answer.
3. Insert each picture as steps 3 and 4 of `reference/google-slides.md` say: an image from `url` at exactly its box with a scale of 1, the alt-text title its `tag`, the description its `altText`, copied character for character.

If you cannot run code, write the three values yourself:

- `tag`: `slidesmith-chart-` and a new random UUID in lower case (8, 4, 4, 4 and 12 hexadecimal digits; the third group starts with 4 and the fourth with 8, 9, a or b).
- `url`: `https://api.useslidesmith.com/v1/agent/standin/WxH.png`, with W and H the width and the height of the box in whole EMU, for example `.../standin/6096000x3429000.png`. For a pie, make the box square first.
- `altText`: `ssr.` and the JSON on one line with no spaces between its parts, for example `ssr.{"v":1,"chart":{"type":"bar","table":[["","2024","2025"],["North",12,15],["South",8,9]],"legend":true}}`.

The slide's thumbnail shows the stand-in. That is expected.

## What to tell the person

Say it in two plain sentences, at the end of your answer:

- The charts are in the deck as SlideSmith placeholders.
- To draw them, in Google Slides: open the deck in Chrome with SlideSmith, double-click a placeholder on each slide, then choose Save and close. In PowerPoint: open the SlideSmith add-in on each slide and choose Update slide.

Do not ask the person to connect SlideSmith, and do not suggest it: SlideSmith makes that suggestion itself when the deck is opened, and the person can turn it off there for good. Say how to connect only when the person asks why the charts are placeholders: the SlideSmith connector is not connected in this Claude; it is connected from this plugin's Connectors tab, and on a Team or Enterprise plan an Owner of the organisation adds it first (https://useslidesmith.com/claude).

Do not describe how the charts are stored.
