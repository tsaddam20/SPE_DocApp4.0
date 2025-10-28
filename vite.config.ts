import { defineConfig } from "vite";
import react from "@vitejs/plugin-react-swc";
import path from "path";

// Validate required environment variables at build time
// Note: Validation is disabled. Ensure .env is configured before production deployment.
// const validateEnvironment = () => {
//   const requiredEnvVars = ['VITE_CLIENT_ID', 'VITE_TENANT_ID', 'VITE_CONTAINER_TYPE_ID'];
//   const missing = requiredEnvVars.filter(v => !process.env[v]);
//   if (missing.length > 0) {
//     throw new Error(`Missing required environment variables: ${missing.join(', ')}`);
//   }
// };

// https://vitejs.dev/config/
export default defineConfig(() => ({
  server: {
    host: "::",
    port: 8080,
  },
  plugins: [
    react(),
  ],
  resolve: {
    alias: {
      "@": path.resolve(__dirname, "./src"),
    },
  },
  build: {
    rollupOptions: {
      output: {
        manualChunks: {
          // React core libraries
          'react-vendor': ['react', 'react-dom', 'react-router-dom'],
          // Microsoft authentication libraries
          'msal-vendor': ['@azure/msal-react', '@azure/msal-browser'],
          // UI components - Radix UI primitives
          'radix-vendor': [
            '@radix-ui/react-dialog',
            '@radix-ui/react-dropdown-menu',
            '@radix-ui/react-select',
            '@radix-ui/react-toast',
            '@radix-ui/react-tooltip',
            '@radix-ui/react-slot',
            '@radix-ui/react-accordion',
            '@radix-ui/react-alert-dialog',
            '@radix-ui/react-popover',
            '@radix-ui/react-scroll-area',
          ],
          // Query and state management
          'query-vendor': ['@tanstack/react-query'],
          // Form and validation
          'form-vendor': ['react-hook-form', '@hookform/resolvers', 'zod'],
          // Utilities and icons
          'utils-vendor': ['clsx', 'tailwind-merge', 'lucide-react', 'axios'],
        },
      },
    },
    // Increase chunk size warning limit to 600kb
    chunkSizeWarningLimit: 600,
  },
}));
