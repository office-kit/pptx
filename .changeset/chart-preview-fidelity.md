---
'@office-kit/pptx-preview': patch
---

fix: charts in the preview now match the layout, scale and default styling of the exported file. Titles and top legends no longer overlap the plot, side legends get their own room, axis labels show full numbers ("3000" instead of "3.0K") at the right intervals, long category labels wrap instead of ending in "…", and category labels stay next to the zero line when a chart has negative values. Default text size, font, line widths, markers, gridlines, data label positions, area stacking order, radar axes and pie sizes were also corrected, and scatter and radar charts now show data labels.
