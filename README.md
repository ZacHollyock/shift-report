# Shift report

An end-of-shift production report for open-pit mining supervisors. The supervisor fills it in on a phone or tablet before knocking off, and one button turns it into a formatted Excel workbook ready to email or drop in the shared drive.

**Before:** the supervisor types into a shared Excel template, a macro copies the sheets out, names the file and opens an email. Totals break when someone overwrites a formula, and the template is awkward on a tablet in the pit.

**After:** a simple form that works on any device, saves as you type, checks the report before export, and produces the same kind of workbook with live formulas and Power BI-ready data tabs.

## What it covers

| Section | What goes in |
| --- | --- |
| Shift details | Date, day or night, pit, supervisor, crew, weather, shift times |
| Safety | Pre-start, toolbox topic, incidents, near misses and hazards with actions |
| Production | Truck loads per excavator, material, source and destination. BCM and tonnes come from truck factors and material densities |
| Equipment | SMU readings per unit, with availability and utilisation worked out from the delays |
| Delays | Delay codes (breakdown, planned maintenance, weather, blast clearance and more) with minutes |
| Drill and blast | Holes, metres and drill hours per rig, metres per hour, and any blast fired |
| Handover | Shift comments and notes for the next shift |

## The Excel export

One workbook named like `Shift Report - 2026-12-26 - Day Shift - Pit 3 - Site.xlsx`, with tabs:

- **Summary:** shift details and the key numbers against target. Every number is a formula linked to the other tabs.
- **Safety, Production, Equipment, Delays, Drill & Blast, Handover:** one tab per section, with totals as live formulas. Equipment availability and utilisation use `SUMIFS` over the Delays tab, so editing a delay updates them.
- **Data_Production and Data_Equipment:** flat Excel tables, one row per line, with date, shift, site and pit on every row. Point Power BI at a folder of these files and append them to build a production history.

## Other features

- **Start next shift:** keeps the crew, supervisor and equipment list, carries SMU end readings across as the next start readings, and flips day to night.
- **Email it:** opens your email app with the subject and a summary filled in (attach the file yourself).
- **Copy summary:** a short text summary for a message or radio handover.
- **Site settings:** truck factors, material densities, shift length, BCM target and report recipients, kept on the device.
- **Works offline:** on the hosted site it caches itself, so it opens with no signal and can be added to a tablet's home screen.

## Privacy

Everything stays in the browser (localStorage). Nothing is sent to a server. The file only leaves the device when the supervisor sends it.

## Tech

Plain HTML, CSS and JavaScript with no build step. Excel files are generated in the browser with [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 (MIT, bundled in `vendor/` so it works offline). Hosted as a static site.

## Demo data

The **Load sample shift** button fills in a made-up day shift at a fictional site (Iron Wattle). The default truck factors and densities are typical round numbers, not from any real operation. Change them in Site settings to match your site.

## Run it locally

Open `index.html` in a browser, or serve the folder with any static server, for example `npx serve .`
