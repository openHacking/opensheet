import { defineConfig } from '@playwright/test';
import common from './playwright.config.js';

export default defineConfig({
  ...common,
  testMatch: [
    'order-workload.spec.ts',
    'order-stable-roundtrip.spec.ts',
    'budget-workload.spec.ts',
    'budget-stable-roundtrip.spec.ts',
    'local-file-review.spec.ts',
  ],
  grep: [
    /order workload preserves native data/,
    /enters, validates and restores the order workload/,
    /saved order workload reimports, recalculates and reopens/,
    /the budget controls connect mixed references and a workbook name/,
    /the budget reopens a Calc save with the workbook name/,
    /downloads the budget with mixed references/,
    /budget reimport preserves mixed reference anchors/,
    /reviews a local XLSX before replacing the workbook/,
    /reviews and reopens the local XLSX saved by LibreOffice/,
    /cancels a pending XLSX read, ignores late results/,
  ],
  use: {
    ...common.use,
    baseURL: 'http://127.0.0.1:4173',
    trace: 'retain-on-failure',
  },
  webServer: {
    command:
      'pnpm exec vite preview --config apps/playground/vite.config.ts --host 127.0.0.1 --port 4173 --strictPort',
    url: 'http://127.0.0.1:4173',
    reuseExistingServer: false,
  },
});
