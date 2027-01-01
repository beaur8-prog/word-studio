import { defineConfig } from '@playwright/test';
import desktop from './playwright.config';

// The Android build ships the same compatibility fonts as macOS and Linux.
// Keep the desktop user agent and viewport when checking those two branches
// on Windows. No changes to the installed fonts or the Windows package.
const baseURL = 'http://127.0.0.1:5195';
export default defineConfig({
  ...desktop,
  metadata: { androidBuild: true },
  webServer: {
    command: 'node node_modules/vite/bin/vite.js --mode android --port 5195',
    url: baseURL, reuseExistingServer: false, timeout: 30000,
  },
  use: { ...desktop.use, baseURL },
  testMatch: 'word-font-fallbacks.spec.ts',
  grep: /uses Latin-only Office substitutes/,
  outputDir: 'test-results/compat-fonts',
});
