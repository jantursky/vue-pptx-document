import { defineConfig, devices } from '@playwright/test'

const port = 4179

export default defineConfig({
  testDir: 'e2e',
  fullyParallel: true,
  forbidOnly: !!process.env.CI,
  retries: process.env.CI ? 1 : 0,
  reporter: process.env.CI ? [['github'], ['list']] : 'list',
  use: {
    baseURL: `http://localhost:${port}`,
    trace: 'retain-on-failure',
  },
  projects: [
    { name: 'chromium', use: { ...devices['Desktop Chrome'] } },
    { name: 'firefox', use: { ...devices['Desktop Firefox'] } },
    { name: 'webkit', use: { ...devices['Desktop Safari'] } },
    // A phone viewport with touch input, for the accessibility checks only: the touch target rules
    // and the stacked layout are what changes there.
    { name: 'phone-chromium', use: { ...devices['Pixel 5'] }, testMatch: /a11y\.spec\.ts/ },
  ],
  webServer: {
    command: `bunx vite preview --port ${port} --strictPort`,
    port,
    reuseExistingServer: !process.env.CI,
  },
})
