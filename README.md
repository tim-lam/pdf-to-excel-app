# PDF to Excel App

Small TypeScript app that accepts multiple PDF uploads, reads their content, and returns one Excel workbook.

## What it does

- Accepts multiple PDF files in one upload.
- Reads embedded PDF content with `pdf-parse`.
- Creates a `Summary` sheet for all uploaded PDFs.
- Creates one text sheet per PDF with `page`, `line`, and `text` columns.
- Creates extra sheets for detected tables when the parser can find them.

## Main files

- `src/server.ts`: Express upload endpoint and download response.
- `src/workbook.ts`: PDF parsing and Excel workbook generation.
- `public/index.html`: Simple upload UI.

## Run locally

```bash
yarn install
yarn dev
```

Open `http://localhost:3000`.

## Build

```bash
yarn build
yarn start
```

## Notes

- The app reads embedded text from PDFs. If a PDF is scanned or image-only, OCR is needed for reliable extraction.
- Table extraction is best-effort.
- The app keeps uploaded files in memory and returns the workbook directly to the browser.

## Next steps

- Improve the mapping from raw PDF text into structured Excel columns.
- Add custom parsing rules for specific PDF layouts or invoice formats.
- Add OCR support for scanned PDFs.
- Add validation, progress states, and better error messages in the UI.
- Add tests around `src/workbook.ts` for the PDF shapes you care about.
