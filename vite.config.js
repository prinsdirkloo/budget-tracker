import { defineConfig } from 'vite';

export default defineConfig(({ command }) => ({
  // GitHub Pages publishes this project under /budget-tracker/; keep local dev at /.
  base: command === 'build' ? '/budget-tracker/' : '/',
}));
