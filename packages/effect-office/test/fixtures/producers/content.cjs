// Shared synthetic content for the produced fixtures. Everything here is made up.
// It mimics the shape of the files real integrations see (timecard reports,
// contracts, setup sheets) and exercises characters outside ASCII.

const title = "Weekly Timecard Report — Unit 4B"

const intro = "This “official” summary covers the efficient staffing workflow for the affiliated office. " +
  "Overtime is flagged at 40 hours; café credits are shown in €."

const header = ["Employee", "Role", "Mon", "Tue", "Wed", "Total"]

const rows = [
  ["José Núñez", "RN", "8.0", "12.0", "8.0", "28.0"],
  ["Zoë Müller", "LPN", "12.0", "12.0", "12.0", "36.0"],
  ["Ana O’Brien", "CNA", "4.5", "8.0", "0.0", "12.5"],
  ["Søren Ødegård", "RN", "12.0", "8.0", "12.0", "32.0"]
]

const footer = "Brand® and Trademark™ are placeholders · Page 1"

const page2 = "Second page: final figures — signed off by the floor manager. Total hours: 108.5."

// The workbook every spreadsheet producer writes. Dates are UTC.
const workbook = {
  header: ["Employee ID", "Name", "Hire Date", "Hourly Rate", "Active", "Notes"],
  people: [
    { id: "00123", name: "José Núñez", hired: new Date(Date.UTC(2024, 0, 15)), rate: 42.5, active: true, notes: "Line one\nLine two" },
    { id: "00124", name: "Zoë Müller", hired: new Date(Date.UTC(2023, 10, 30, 8, 30)), rate: 38.25, active: false, notes: "Bold and italic" },
    { id: "00125", name: "Ana O’Brien", hired: new Date(Date.UTC(1999, 11, 31)), rate: 0.125, active: true, notes: null }
  ],
  total: 80.875,
  second: "Q1 & Q2 'data' €",
  hidden: "Lookup"
}

module.exports = { title, intro, header, rows, footer, page2, workbook }
