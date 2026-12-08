# Forge TPM — CNC Maintenance Planner

A professional browser-based tool for turning CNC machine manuals into an editable preventive maintenance schedule.

## Features

- Upload and parse searchable PDF machine manuals locally in your browser.
- Detect maintenance activities with Daily, Weekly, Monthly, Quarterly, 6 Monthly, and Annual intervals.
- Review, search, filter, add, edit, and delete maintenance tasks.
- Export the complete schedule as CSV or as an Excel workbook with a sheet for each interval.
- Responsive engineering-inspired interface; uploaded documents are not sent to a server.

## Run locally

```bash
npm install
npm run dev
```

Open the local URL printed by Vite. Create a production build with `npm run build`.

## PDF extraction notes

Extraction is heuristic and identifies lines containing recognizable frequency terms. Scanned/image-only PDFs need OCR and are not currently supported. Always verify extracted tasks, intervals, and manufacturer instructions before using a schedule for real maintenance; this tool does not replace the machine manufacturer's manual or site safety procedures.
