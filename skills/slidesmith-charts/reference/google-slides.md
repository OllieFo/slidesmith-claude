# SlideSmith charts in a Google Slides deck

Use this when the deck is a Google Slides deck and a Google Slides connector that sends update requests to the deck is available. It needs no script and no download: Google fetches each picture from its address.

1. Read the deck: its page size in EMU, and the slide each chart goes on. Decide each chart's box in EMU (x, y, w and h on the slide), leaving room for the slide's title. If you can read the theme colours and the body font, pass them as `theme` and `font`; otherwise leave them out.
2. Make ONE `create_charts` call with `host` set to `slides`, `slide` set to the page size, and for each chart its `ref`, `type`, `box`, `table` and options, as in the main skill.
3. For each chart in the answer, in the order of its `pictures`, insert an image on the chart's slide from the picture's `url`, at exactly its box: `widthEmu` by `heightEmu`, placed at `xEmu`, `yEmu`, with a scale of 1. Give every image its own object id.
4. Set each image's alt text. The title is the picture's `tag`. On the plot picture (the first one) the description is its `altText`, copied exactly, character for character. A picture with no `altText` gets a title only.
5. Send the images of one chart in one batch. One refused image address fails its whole batch, and the addresses live one hour: when they have expired, call `create_charts` again.
6. Look at the slide's thumbnail. Do not crop, resize or recolour the pictures.

If the connector cannot set an image's alt text, stop and say so: without it the pictures are plain pictures and cannot be opened in SlideSmith. Offer a PowerPoint file instead, which the person can upload to Google Slides with its charts intact.

The person opens a chart in SlideSmith by double-clicking it in Google Slides.
