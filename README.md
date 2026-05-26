# MetalCalc

MetalCalc is a clean one-page web app for calculating metal sheet weight and cost. It helps users create a simple quotation by entering sheet dimensions, material density, quantity, and price per kg.

Current version: v4.2.

## Project Status

- Stable local version
- Ready for deployment

## Tech Stack

- Vite
- React
- TypeScript
- ExcelJS

## Features

- Optional quotation details
- Metal sheet weight calculation
- Cost calculation
- Editable density
- Material presets
- Multiple quotation lines
- Totals
- Copy summary
- CSV export
- Styled Excel export with quotation details
- Polished hero section and portfolio-ready presentation

## Design Notes

MetalCalc v4.2 adds a more polished public presentation with a stronger hero section, compact feature highlights, refined card styling, subtle transitions, and improved visual hierarchy while keeping the calculator workflow stable.

## Run Locally

Install dependencies:

```bash
npm install
```

Start the development server:

```bash
npm run dev
```

Build for production:

```bash
npm run build
```

## Deploying to Vercel

Import the GitHub repository into Vercel and use these settings:

- Framework preset: Vite
- Build command: `npm run build`
- Output directory: `dist`

## Notes

The calculator uses theoretical density values. Final weights may vary depending on tolerances, material standards, and supplier specifications.

Excel export uses ExcelJS to generate styled `.xlsx` files.
