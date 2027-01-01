import { readFileSync, readdirSync } from "node:fs";
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
// Android assets may be built on a Windows host. Desktop builds target the host.
export default defineConfig(({ mode }) => {
  const compat = mode === 'android' || process.platform === 'darwin' || process.platform === 'linux';
  return {
    publicDir: compat ? 'src/assets/fonts/compat' : 'public',
    define: { 'import.meta.env.STUDIO_COMPAT_FONTS': JSON.stringify(compat) },
    plugins: [react(), {
      name: 'compat-fonts',
      apply: 'build',
      enforce: 'pre',
      generateBundle() {
        // Android packages dist alone, without the desktop license directory.
        if (!compat) return;
        for (const file of readdirSync('electron/licenses')) {
          if (/^(Noto|StudioHumanist|TeXGyreAdventor|LPPL-)/.test(file)) {
            this.emitFile({ type: 'asset', fileName: 'licenses/' + file, source: readFileSync('electron/licenses/' + file) });
          }
        }
      },
      transform(css, id) {
        // Only omit the legacy alternate of an identical WOFF2 source.
        if (!compat || !/\/@fontsource\/noto-(sans|serif)-kr\/(400|700)\.css$/.test(id)) return;
        return css.replace(/(url\(([^)]+)\.woff2\) format\('woff2'\)), url\(\2\.woff\) format\('woff'\)/g, '$1');
      },
    }],
    base: "./",
    // The HWP module is first imported from a Worker. Discover it before serving
    // pages so Vite cannot reload the open document during the first HWP import.
    optimizeDeps: { include: ['@rhwp/core', 'sax', 'crc-32'] },
    server: {
      host: "127.0.0.1", port: 5191, strictPort: true,
      // A long Playwright run can create thousands of trace files. Watching
      // those while running the layout corpus stalls new pages on Windows.
      watch: { ignored: ['**/.cache/**', '**/test-results/**', '**/playwright-report/**'] },
    },
  };
});
