import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { VitePWA } from 'vite-plugin-pwa';
import { readFileSync } from 'node:fs';

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf-8'));

export default defineConfig({
  base: './',
  define: {
    __APP_VERSION__: JSON.stringify(pkg.version || '1.0.0')
  },
  plugins: [
    react(),
    VitePWA({
      registerType: 'autoUpdate',
      includeAssets: [
        'favicon.ico',
        'favicon-32x32.png',
        'apple-touch-icon.png',
        'logo-goc.png',
        'pwa-192x192.png',
        'pwa-512x512.png',
        'pwa-maskable-192x192.png',
        'pwa-maskable-512x512.png',
        'data/field_registry_default.json',
        'data/classification_refs.json',
        'data/wildlife_management_sample.json'
      ],
      manifest: {
        name: 'Quản lý cơ sở nuôi động vật hoang dã',
        short_name: 'QL ĐVHD',
        description: 'Ứng dụng Offline-first quản lý cơ sở nuôi động vật hoang dã, tồn kho, biến động, pháp lý và đồng bộ Google Drive',
        lang: 'vi',
        start_url: './',
        scope: './',
        display: 'standalone',
        orientation: 'any',
        background_color: '#024312',
        theme_color: '#024312',
        categories: ['government', 'productivity', 'utilities'],
        icons: [
          {
            src: 'pwa-192x192.png',
            sizes: '192x192',
            type: 'image/png',
            purpose: 'any'
          },
          {
            src: 'pwa-512x512.png',
            sizes: '512x512',
            type: 'image/png',
            purpose: 'any'
          },
          {
            src: 'pwa-maskable-192x192.png',
            sizes: '192x192',
            type: 'image/png',
            purpose: 'maskable'
          },
          {
            src: 'pwa-maskable-512x512.png',
            sizes: '512x512',
            type: 'image/png',
            purpose: 'maskable'
          }
        ]
      },
      workbox: {
        globPatterns: ['**/*.{js,mjs,css,html,ico,png,svg,json,woff2,ttf}'],
        // Exclude mutable legal & core registry JSON from CacheFirst precache so NetworkFirst always fetches latest online
        globIgnores: [
          '**/data/legal_registry.json',
          '**/data/tt66_2026_animals.json',
          '**/data/tt85_2025_animals.json',
          '**/data/field_registry_default.json',
          '**/data/cites_index_compact.json'
        ],
        maximumFileSizeToCacheInBytes: 8 * 1024 * 1024,
        navigateFallback: 'index.html',
        runtimeCaching: [
          {
            urlPattern: /\/data\/(legal_registry|tt66_2026_animals|tt85_2025_animals|field_registry_default|cites_index_compact)\.json$/i,
            handler: 'NetworkFirst',
            options: {
              cacheName: 'legal-and-core-data-cache',
              networkTimeoutSeconds: 4,
              expiration: {
                maxEntries: 20,
                maxAgeSeconds: 60 * 60 * 24 * 30
              },
              cacheableResponse: {
                statuses: [0, 200]
              }
            }
          },
          {
            urlPattern: /^https:\/\/[abc]\.tile\.openstreetmap\.org\/.*/i,
            handler: 'CacheFirst',
            options: {
              cacheName: 'osm-tiles-cache',
              expiration: {
                maxEntries: 300,
                maxAgeSeconds: 60 * 60 * 24 * 30
              },
              cacheableResponse: {
                statuses: [0, 200]
              }
            }
          }
        ]
      },
      devOptions: {
        enabled: true
      }
    })
  ],
  build: {
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (!id.includes('node_modules')) return undefined;
          if (id.includes('exceljs')) return 'vendor-exceljs';
          if (id.includes('/xlsx/') || id.includes('\\xlsx\\')) return 'vendor-xlsx';
          if (id.includes('/docx/') || id.includes('\\docx\\')) return 'vendor-docx';
          if (id.includes('pdfmake')) return 'vendor-pdfmake';
          if (id.includes('pdfjs-dist')) return 'vendor-pdfjs';
          if (id.includes('leaflet')) return 'vendor-leaflet';
          if (id.includes('dexie')) return 'vendor-dexie';
          if (id.includes('react-dom') || id.includes('/react/') || id.includes('\\react\\')) return 'vendor-react';
          return undefined;
        }
      }
    }
  },
  server: {
    port: 5173,
    strictPort: false
  }
});
