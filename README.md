# omni-forge

Merge and organize **PowerPoint (`.pptx`)**, **Word (`.docx`)**, and **PDF (`.pdf`)** files directly in your browser without losing formatting or uploading your files to a server.

**Live App:** [omni-forge-nu.vercel.app](https://omni-forge-nu.vercel.app)

## Features

- **PowerPoint Merger (`/pptx`)**: Combine multiple presentations, select or reorder individual slides, adjust slide size (`Wide 16:9`, `Classic 4:3`, or `Match 1st`), keep each file's look or match the first file, swap fonts, and replace missing or broken images.
- **Word Merger (`/docx`)**: Combine Word documents or select specific sections, drag to reorder, control page breaks between files or sections, keep each file's original look or match the first document, swap fonts, and preserve headers, footers, numbered lists, footnotes, and images.
- **PDF Merger (`/pdf`)**: Preview pages visually, drag to reorder or rotate pages, match page sizes (`A4` or `US Letter`), preserve or group Table of Contents bookmarks, and keep fillable forms editable or lock them in.

## Privacy & Architecture

- **100% Client-Side**: All file parsing, reordering, and merging happens locally in your browser—nothing is uploaded to a server.
- **Automatic Cleanup**: Source files are automatically cleared from memory as soon as your merged file downloads.
- **Zero Storage**: No database, no accounts, no file history, and no daily limits.

## Screenshots

### Home Hub
![omni-forge Home](<docs/screenshots/Screenshot (143).png>)

### PowerPoint Merger
![PowerPoint Merger](<docs/screenshots/Screenshot (144).png>)

### Word Merger
![Word Merger](<docs/screenshots/Screenshot (145).png>)

### PDF Merger
![PDF Merger](<docs/screenshots/Screenshot (146).png>)

## Local Development

```bash
npm install
npm run dev
```