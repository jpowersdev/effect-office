// Produces typst.pdf with typst's bundled fonts (run with --ignore-system-fonts). See README.md.
#set document(title: "Weekly Timecard Report — Unit 4B", date: none)
#set page(paper: "us-letter", margin: 50pt, footer: [Brand® and Trademark™ are placeholders · Page #context counter(page).display()])
#set text(font: "Libertinus Serif", size: 10pt)

= Weekly Timecard Report — Unit 4B

This “official” summary covers the efficient staffing workflow for the affiliated office. Overtime is flagged at 40 hours; café credits are shown in €.

#table(
  columns: (120pt, 50pt, 50pt, 50pt, 50pt, 60pt),
  [*Employee*], [*Role*], [*Mon*], [*Tue*], [*Wed*], [*Total*],
  [José Núñez], [RN], [8.0], [12.0], [8.0], [28.0],
  [Zoë Müller], [LPN], [12.0], [12.0], [12.0], [36.0],
  [Ana O’Brien], [CNA], [4.5], [8.0], [0.0], [12.5],
  [Søren Ødegård], [RN], [12.0], [8.0], [12.0], [32.0],
)

#columns(2)[
  The left column flows first. Office staffing affirms the fluffy figures.
  #colbreak()
  The right column flows second. Ligatures: fi fl ffi ffl.
]

#pagebreak()
Second page: final figures — signed off by the floor manager. Total hours: 108.5.
