# create_charts options

Each key is optional. A key that does not apply to the chart type refuses that chart, and the message says which. The values are in the order the server accepts them.

- `orientation`: `up`, `right`, `down` or `left`. Absent means `up`.
- `layout`: bar only, `stacked` (default) or `sideBySide`.
- `share`: true for a 100 % chart. Bar, mekko and area.
- `lines`: a list of series names (exact text of the series). Bar: the series drawn as lines. Boxdot: the series whose dots a line runs through (by default a boxdot series is dots alone).
- `joins`: boxdot only, a list of `{ "from": "Series name", "to": "Series name", "box": true }`. A join links the two series' dots in every category (a range); `box` draws it as a box between the two values, and a box covers any dot of another series that lies between them.
- `roles`: waterfall only, one entry per category: `start`, `total` or null. A total whose cells are null is the running total.
- `widths`: mekko without `share`, one number above 0 per category. Left out, the columns take their totals as widths.
- `labels`: `{ "values": true, "totals": true, "shows": ["value", "share"] }`. `values` is the number in each segment (on a scatter, the point names), `totals` the number above each stack, `shows` what a label says: the value, the share, or both. Where each bar holds one series (one series, side by side, a waterfall) both `values` and `totals` mean the one number above the bar.
- `format`: `{ "decimals": 1, "scale": 1000, "percent": true, "prefix": "$", "after": "m" }`. `decimals` is 0 to 3. `scale` divides the values and is one of 1000000000, 1000000, 1000, 0.01, 0.001, 0.000001, 0.000000001. `prefix` and `after` are 32 characters at most. It applies to the labels and the axis numbers; a growth rate stays a bare percent.
- `legend`: true or false. Left out means no legend.
- `axis`: `{ "numbers": true, "gridlines": false, "title": "Revenue", "min": 0, "max": 100 }`, the value axis. `numbers: false` removes the axis with its numbers. `title` is refused on a scatter (its titles are its header cells); `min` and `max` are refused on a 100 % chart.
- `dates`: `dayFirst` or `monthFirst`, when the categories are dates.
- `fontSize`: points, a whole number from 6 to 96.
- `colors`: `{ "Series name": "#rrggbb" }` to highlight one series. Every other series takes the deck theme.
- `annotations`: a list of `{ "kind": "cagr", "from": "Category", "to": "Category" }`, `{ "kind": "difference", "from": "Category", "to": "Category" }` or `{ "kind": "reference", "value": 50, "label": "Target" }`. A growth rate (`cagr`) is for a bar or a waterfall chart, a `difference` for those and a boxdot, both with two categories or more; a `reference` line is for every type but a pie.
- `numbers`: at the top level of the call, `point` or `comma`, the decimal mark.

A series or a category is always named by its exact text. Limits: 1 to 32 charts a call, 64 series, 512 categories, 4096 points.
