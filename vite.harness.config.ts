/**
 * Vite config for the dev-only interactive-viewer harness server. It extends
 * the library config untouched (so the library build and `bun run dev` are
 * unaffected) and adds the harness identity marker plus, when the manual-device
 * CLI sets the HARNESS_* variables, the same-origin result collector.
 *
 *   bunx vite --config vite.harness.config.ts --port 4173 --strictPort --host 127.0.0.1
 */
import { mergeConfig, type Plugin, type ViteDevServer } from 'vite'
import { fileURLToPath } from 'node:url'
import { join } from 'node:path'
import baseConfig from './vite.config'
import { harnessPlugin } from './scripts/harness/vite-plugin'
import type { CollectorConfig } from './scripts/harness/collector'
import type { FixtureId, HarnessMode, HarnessProfile } from './src/debug/harness/types'

const env = process.env
const collect: CollectorConfig | null = env.HARNESS_COLLECT_TOKEN
  ? {
      token: env.HARNESS_COLLECT_TOKEN,
      outputDir: env.HARNESS_OUTPUT ?? '',
      expect: {
        profile: (env.HARNESS_PROFILE ?? 'desktop') as HarnessProfile,
        mode: (env.HARNESS_MODE ?? 'smoke') as HarnessMode,
        requestedFixtureId: (env.HARNESS_FIXTURE ?? 'F1') as FixtureId,
      },
    }
  : null
if (collect && !collect.outputDir) throw new Error('HARNESS_COLLECT_TOKEN requires HARNESS_OUTPUT')

/**
 * Lazy chunks the library reaches only through dynamic import(). A page
 * cannot import them statically without defeating the laziness the
 * paged-toolbar spec holds open, so once viewer-e2e.tsx, viewer-perf.tsx or
 * slideshow-start.tsx, assistant-chrome.tsx
 * (pages that render <OfficeFile>, whose file-name parser is lazy, and paged
 * documents) is served, they are warmed into the module graph, which is
 * what lets the locked-down server serve them. Nothing is warmed for a bare
 * server, so the LAN lockdown is unchanged until such a page loads.
 */
function lazyPagedChunks(): Plugin {
  let server: ViteDevServer | undefined
  return {
    name: 'officeview-harness-lazy-paged-chunks',
    apply: 'serve',
    configureServer(s) { server = s },
    transform(_code, id) {
      const page = id.split('?')[0]
      if (!server || !/\/src\/debug\/(viewer-(e2e|perf)|assistant-chrome|slideshow-start|stream-viewer)\.tsx$/.test(page)) return
      for (const url of [
        '/src/components/paged/PagedChrome.tsx',
        '/src/components/zoomRouting.ts',
        '/src/components/paged/printDocument.ts',
        '/src/components/fileName.ts',
        // The chart engine (DOCX/PPTX/XLSX charts), loaded by xlsx/chartLoader's dynamic import.
        '/src/charts/index.ts',
        // Dev-server warmup only; the library CF bridge remains a dynamic import.
        '/src/xlsx/cf/limits.ts',
        // The CF rule parser, paint preparation and derived-text scopes, loaded by
        // cfLoader/xlsx-cf dynamic imports when a sheet carries CF rules.
        '/src/xlsx/cf/parse.ts',
        '/src/xlsx/cf/render.ts',
        '/src/xlsx/cf/text.ts',
        // The CF service and capture stream, loaded by paged import/source
        // dynamic imports on the worker path.
        '/src/xlsx/cf/service.ts',
        '/src/xlsx/cf/capture.ts',
        // The pivot, table-style and slicer/timeline engines (xlsx/pivotLoader, tableStyleLoader, pagedSource, pagedDrawings, pagedFormatting).
        '/src/xlsx/pivots/index.ts',
        // The pivot controls (client, button layer, menus), InteractiveSheetDoc's dynamic import on a sheet with pivots.
        '/src/components/xlsx/pivot/PivotButtonLayer.tsx',
        // Task 30's pivot chart gate, which the pivot client imports for a pivot with linked charts.
        '/src/xlsx/pivots/session/charts.ts',
        // The linked-control transaction (slicer/timeline apply and commit), the worker's
        // controlApply dynamic import in the viewer worker (src/worker/viewerSession.ts).
        '/src/xlsx/pivots/slicers/transaction.ts',
        '/src/xlsx/pivots/load.ts',
        '/src/xlsx/storage/pagedDrawings.ts',
        '/src/xlsx/tableStyles/regionLayer.ts',
        '/src/xlsx/tableStyles/parseStylesExtras.ts',
        // The decoded remote region layer (viewerRemoteRegionStyles, worker Find).
        '/src/xlsx/tableStyles/remoteLayer.ts',
        // Slide appearance enrichment (getPaintables' dynamic import) and the slideshow chunk.
        '/src/pptx/appearance/index.ts',
        '/src/slideshow/index.ts',
        // The stream client (useOfficeFile's dynamic import) and the remote view (OfficeDoc's lazy dispatch).
        '/src/stream/remote/open.ts',
        '/src/components/remote/RemoteDocView.tsx',
        // Stage 4a: the tiles-mode sheet view (RemoteDocView's lazy route when the session serves sheet tiles).
        '/src/components/remote/RemoteSheetView.tsx',
        // The remote slide show (stream/remote/present-start's dynamic import, Stage 3c).
        '/src/stream/remote/show.ts',
      ]) void server.warmupRequest(url)
    },
  }
}

/**
 * The CSP-hardened slideshow page (src/debug/slideshow-csp.html, slideshow
 * plan S2-2): its policy allows scripts only with the page nonce, so the
 * dev server stamps that nonce on the page's script tags (Vite's client and
 * the React preamble included). `?styles=nonce` tightens `style-src` to the
 * nonce and stamps it on the page's own stylesheet links. No other page is
 * touched.
 */
function cspHarnessPage(): Plugin {
  return {
    name: 'officeview-harness-csp-page',
    apply: 'serve',
    transformIndexHtml: {
      order: 'post',
      handler(html, ctx) {
        if (!ctx.path.endsWith('/src/debug/slideshow-csp.html')) return html
        let out = html.replace(/<script(?![^>]*\snonce=)/g, '<script nonce="ovcsp"')
        if (/[?&]styles=nonce(&|$)/.test(ctx.originalUrl ?? '')) {
          out = out.replace("style-src 'self'", "style-src 'nonce-ovcsp'").replace(/<link rel="stylesheet"/g, '<link nonce="ovcsp" rel="stylesheet"')
        }
        return out
      },
    },
  }
}

export default mergeConfig(baseConfig, {
  // The S8.4 kernel scenarios reuse the S0.2 fixture builders, whose module
  // imports node:crypto for digests the harness never computes.
  resolve: { alias: { 'node:crypto': fileURLToPath(new URL('./src/debug/harness/nodeCryptoShim.ts', import.meta.url)) } },
  plugins: [harnessPlugin({ root: fileURLToPath(new URL('.', import.meta.url)), collect }), lazyPagedChunks(), cspHarnessPage()],
  // LAN-mode lockdown: the harness page only needs its own directory (plus the
  // node_modules its react/jszip imports resolve to). Everything else in the
  // checkout — package.json, library sources, other configs — is denied, even
  // though the server binds all interfaces in manual mode. src/styles holds the
  // stylesheet the pages import (its Tailwind/scoping pipeline is inherited
  // from vite.config.ts through mergeConfig; never registered twice).
  server: {
    fs: {
      strict: true,
      allow: [join(fileURLToPath(new URL('.', import.meta.url)), 'src', 'debug'), join(fileURLToPath(new URL('.', import.meta.url)), 'src', 'styles'), join(fileURLToPath(new URL('.', import.meta.url)), 'node_modules')],
    },
  },
})
