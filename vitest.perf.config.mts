// Замеры производительности на большом файле (генерируется один раз во временную папку).
import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['tests-perf/**/*.perf.ts'],
    testTimeout: 120_000,
    fileParallelism: false,
  },
});
