import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
export default defineConfig({
  // Keep Latin subsets and their OFL notice out of other platform builds.
  publicDir: process.platform === 'darwin' ? 'src/assets/fonts/mac' : 'public',
  define: { 'import.meta.env.STUDIO_MAC_FONTS': JSON.stringify(process.platform === 'darwin') },
  plugins: [react(), {
    name: 'mac-noto-woff2-only',
    apply: 'build',
    enforce: 'pre',
    transform(css, id) {
      // Only omit the legacy alternate of an identical WOFF2 source.
      if (process.platform !== 'darwin' || !/\/@fontsource\/noto-(sans|serif)-kr\/(400|700)\.css$/.test(id)) return;
      return css.replace(/(url\(([^)]+)\.woff2\) format\('woff2'\)), url\(\2\.woff\) format\('woff'\)/g, '$1');
    },
  }],
  base: "./",
  // The HWP module is first imported from a Worker. Discover it before serving
  // pages so Vite cannot reload the open document during the first HWP import.
  optimizeDeps: { include: ['@rhwp/core'] },
  server: {
    host: "127.0.0.1", port: 5191, strictPort: true,
    // A long Playwright run can create thousands of trace files. Watching
    // those while running the layout corpus stalls new pages on Windows.
    watch: { ignored: ['**/.cache/**', '**/test-results/**', '**/playwright-report/**'] },
  },
});
