// Ручная проверка ИИ с НАСТОЯЩИМ ключом OpenRouter (тратит деньги со счёта; в обычные прогоны не входит).
import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['tests-live/**/*.live.ts'],
    testTimeout: 120_000,
    fileParallelism: false,
  },
});
