# Shift report

An end-of-shift production report for open-pit mining supervisors. The supervisor fills it in on a phone or tablet before knocking off, and one button turns it into a formatted Excel workbook ready to email or drop in the shared drive.

**Before:** the supervisor types into a shared Excel template, a macro copies the sheets out, names the file and opens an email. Totals break when someone overwrites a formula, and the template is awkward on a tablet in the pit.

**After:** a simple form that works on any device, saves as you type, checks the report before export, and produces the same kind of workbook with live formulas and Power BI-ready data tabs.

## What it covers

| Section | What goes in |
| --- | --- |
| Shift details | Date, day or night, pit, supervisor, crew, weather, shift times |
| Safety | Pre-start, toolbox topic, incidents, near misses and hazards with actions |
| Production | Truck loads per excavator, material, source and destination, with BCM and tonnes estimated from truck factors and bank densities. Or the totals the FMS reports, or skipped (see capture modes) |
| Equipment | SMU readings per unit (or FMS hours), with availability and utilisation worked out from the delays |
| Delays | Delay codes (breakdown, planned maintenance, weather, blast clearance and more) with minutes |
| Drill and blast | Holes, metres and drill hours per rig, metres per hour, and any blast fired |
| Crew on shift | People from the chosen crew, with anyone away unticked |
| Handover | Shift comments and notes for the next shift |

## Capture modes and data sources

Each site picks, in Site setup, how production, equipment hours and delays are captured:

- **Manual:** loads × the site's truck factor gives an **estimated** BCM, and the material's bank density gives estimated tonnes. Hours come from SMU readings and delays are logged by hand.
- **FMS:** type in, or import as CSV, the totals the fleet management system reports.
- **Not captured:** the section is skipped and its figures are left out, not shown as zero.

**FMS import** reads a CSV export and shows a preview before anything changes. Rows for another date, shift or site are skipped, as are numbers that aren't numbers of 0 or more and units that aren't in the site's fleet. A file with missing or doubled columns isn't imported at all. A file with no date or shift column gets a warning.

If the FMS is down on a shift, the supervisor ticks **FMS unavailable** and enters figures by hand. Every screen, sheet and data row names its source (Estimated from truck factors, Reported by FMS, Estimated from truck factors (FMS unavailable), Not captured), so estimated, reported and missing figures can't be mixed up.

Truck factors can be set per truck type and per material. A factor with a material wins over the truck's general factor.

## Blank is not zero, and checks

A missing reading stays blank all the way through to Excel: no 0 loads, no 100% availability for a unit nothing was recorded for. The report flags, without changing the numbers: duplicate unit IDs, SMU end below start, operating hours over the hours a unit was available, down time over the shift, hours adding up to more than the shift, overlapping delays on the same unit, delays for units not on the list, and load lines with no truck factor or density.

## Settings stay with the report

A report follows the device's site setup until it is first exported. From then on it keeps its own copy of the truck factors, densities, capture modes and target, and that copy travels inside the exported file. Reopening an old report on any device gives the same figures, even if the site's truck factors have changed since. **Use current site setup** applies today's settings, but only when someone chooses it.

## Draft and final

**Export draft** works at any time and is for backups. **Mark final and export** only works when every check passes. Changing a final report makes it a draft again, and the next export is a new revision.

## The Excel export

Each report has an ID like `SR-20261227-0602-K7Q`. Every export bumps the revision, so the file is named like `Shift Report - 2026-12-26 - Day Shift - Pit 3 - Site - rev 1.xlsx`, with tabs:

- **Crew:** who was on shift and who was away.
- **Summary:** report ID, revision, export time, the source of each dataset, and the key numbers against target. Numbers are formulas linked to the other tabs. Any checks still open are listed.
- **Safety, Production, Equipment, Delays, Drill & Blast, Handover:** one tab per section, with totals as live formulas. Equipment availability and utilisation use `SUMIFS` over the Delays tab, so editing a delay updates them.
- **ReportMetadata:** one machine-readable row per export: schema version, report ID, revision, Draft or Final, validation result, error and missing counts, site, pit, date, shift, capture modes, data sources and the time its settings were taken.
- **Data_Production and Data_Equipment:** flat Excel tables, one row per line, with report ID, revision, export time, date, shift, site, pit and data source on every row. They're a locked snapshot of that revision (sheet protection, sorting and filtering still allowed), so they can't drift from the formula tabs. To correct a report, change it in the app (or open the exported file there) and export the next revision. The three tables and their columns are the same in every export. When a section isn't captured or has no lines, its table holds one NoData row, so the shape never changes. Point Power BI at a folder of these files, keep Status = Final, keep the highest revision per ReportID, and drop NoData rows.

## Site setup

Each site sets itself up once in the **Site setup** tab: site name, capture modes, pits, fleet, crews (people and roles), truck factors and material densities. **Save setup as Excel** downloads a workbook (`Site setup - <site>.xlsx`) with a tab for each list, which can also be edited straight in Excel.

On any device, upload that file (from Site setup, or the banner on the report) and every report starts ready: the pit and crew become dropdowns, picking a crew fills in the crew on shift (untick anyone away), sets the supervisor and loads the fleet as the equipment list, and operators are picked from the people on shift. The setup is remembered on the device after the first upload.

Real names live only in each site's own setup file, never in this repo. **Try the demo site** loads a made-up site (Iron Wattle) to explore.

## Other features

- **Start next shift:** keeps the crew, supervisor and equipment list, carries SMU end readings across as the next start readings, and flips day to night.
- **Email it:** opens your email app with the subject and a summary filled in (attach the file yourself).
- **Copy summary:** a short text summary for a message or radio handover.
- **Works offline:** on the hosted site it caches itself, so it opens with no signal and can be added to a tablet's home screen.

## Not losing work

- The report saves on the device as you type, and again the moment the tab closes, the app is switched away from or the phone locks. Reopening shows a welcome-back note with the report as it was left.
- The site setup is kept on the device too, after the first upload.
- Exporting mid-shift is a backup: every exported workbook carries a hidden copy of the form, so **Open a saved report** picks it up again on this device or any other.
- Private or incognito windows, clearing the browser's data, or switching devices start fresh, because nothing is stored on a server. That's when the exported file or the setup file brings the work back.

## Privacy

Everything stays in the browser (localStorage). Nothing is sent to a server. The file only leaves the device when the supervisor sends it.

## Tech

Plain HTML, CSS and JavaScript with no build step. Excel files are generated in the browser with [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 (MIT, bundled in `vendor/` so it works offline). Hosted as a static site.

## Demo data

The **Load sample shift** button fills in a made-up day shift at a fictional site (Iron Wattle). The default truck factors and densities are typical round numbers, not from any real operation. Change them in Site settings to match your site.

## Tests

```
npm install
npm test
```

The tests load the real page and scripts in jsdom and drive them like a supervisor would. They cover importing the wrong shift (other dates, shifts and sites, bad numbers, unknown units, missing columns), switching capture modes, reopening an old report after the site's truck factors change, exporting a revised report without duplicating records downstream, and draft versus final. GitHub Actions runs them on every push.

## Run it locally

Open `index.html` in a browser, or serve the folder with any static server, for example `npx serve .`
