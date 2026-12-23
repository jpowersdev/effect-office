---
"@jpowersdev/effect-office": minor
---

Charts for slides and worksheets, written and read back through one model.

- New `Chart` module: column, bar, line, area, pie, doughnut and scatter charts, stacked as they are or as percentages, with series drawn as another kind, and series measured on a secondary axis. Charts take titles, legends, data labels, axes (titles, scale, number formats, gridlines, log scale, reversed, rotated labels), colors for each series and point, line widths and dashes, markers, smoothing, and how missing values are drawn. A chart that PowerPoint or Excel would refuse to open, such as a label position the chart does not have, throws an `OfficeError` instead.
- `Pptx.chart` places a chart on a slide, and `Pptx.placeholderChart` fills a layout's chart or content placeholder. The data is also kept in a workbook inside the presentation, so PowerPoint's Edit Data opens it.
- `Xlsx.addChart` adds a chart to a worksheet. With `data`, it writes the chart's data into cells and draws the chart from them, but it does not overwrite cells that hold something else. A workbook without a theme gets one, so series take the theme's colors.
- `Pptx.charts` and `Xlsx.charts` read charts back into the same model, including charts made by other applications. Radar, bubble, stock and surface charts are left out.
- A slide copied with `Pptx.flatMap` gets its own copy of each chart and its workbook, because two slides cannot share one.
- `Opc.addPackage` keeps one package inside another, and zips it when the outer package is written. `Opc.copyRelationships` can copy the parts of some relationship types rather than share them.

Breaking: `Pptx.Shape` and `Pptx.PlaceholderContent` now include charts, so code that switches over every case needs a case for them.
