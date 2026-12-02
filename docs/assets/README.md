# Project images

`sales-dashboard.png` and `table-to-code.png` are captures of the playground's sample workbooks. `social-preview.png` is a 1280 × 640 share card that uses the Sales Dashboard capture. The same card is published by the playground for link previews and can be uploaded as the repository's social preview.

To refresh the images, install the Playwright Chromium browser with `pnpm exec playwright install chromium`. Start `pnpm dev` in one terminal, then run `node scripts/capture-preview.mjs` from the repository root in another. The script updates the playground's public copy of the share card as well.
