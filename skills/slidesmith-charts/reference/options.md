# create_charts options

Each key is optional. A key that does not apply to the chart type refuses that chart, and the message says which. The values are in the order the server accepts them.

- `orientation`: `up`, `right`, `down` or `left`. Absent means `up`.
- `layout`: bar only, `stacked` (default) or `sideBySide`.
- `share`: true for a 100 % chart. Bar, mekko and area.
- `lines`: bar only, a list of series names (exact text of the series) to draw as lines.
- `roles`: waterfall only, one entry per category: `start`, `total` or null. A total whose cells are null is the running total.
- `widths`: mekko without `share`, one number per category.
- `labels`: `{ "values": true, "totals": true, "shows": ["value", "share"] }`.
- `format`: `{ "decimals": 1, "scale": 1000, "percent": true, "prefix": "$", "after": " m" }`.
- `legend`: true or false.
- `axis`: `{ "numbers": true, "gridlines": false, "title": "Revenue", "min": 0, "max": 100 }`, the value axis.
- `dates`: `dayFirst` or `monthFirst`, when the categories are dates.
- `fontSize`: points.
- `colors`: `{ "Series name": "#rrggbb" }` to highlight one series. Every other series takes the deck theme.
- `annotations`: a list of `{ "kind": "cagr", "from": "Category", "to": "Category" }`, `{ "kind": "difference", "from": "Category", "to": "Category" }` or `{ "kind": "reference", "value": 50, "label": "Target" }`.
- `numbers`: at the top level of the call, `point` or `comma`, the decimal mark.

A series or a category is always named by its exact text. Limits: 1 to 32 charts a call, 64 series, 512 categories, 4096 points.
