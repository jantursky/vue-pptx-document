import AxeBuilder from '@axe-core/playwright'
import { expect, test, type Page } from '@playwright/test'

const TAGS = ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'wcag22aa']
const EXAMPLES = ['example-minimal', 'example-layout', 'example-charts', 'example-report']

// WCAG 2.2 A and AA. Inside the slide previews, colors are the deck author's choice, so
// contrast is checked everywhere except there; every other rule covers the slides too.
const audit = async (page: Page) => {
  const page_ = await new AxeBuilder({ page }).withTags(TAGS).exclude('[data-pptx-slide]').analyze()
  const slides = await new AxeBuilder({ page })
    .withTags(TAGS)
    .include('[data-pptx-slide]')
    .disableRules(['color-contrast'])
    .analyze()
  return [...page_.violations, ...slides.violations].map(
    ({ id, help, nodes }) => `${id}: ${help} (${nodes.map((node) => node.target.join(' ')).join(', ')})`,
  )
}

for (const colorScheme of ['light', 'dark'] as const) {
  test.describe(`${colorScheme} theme`, () => {
    test.use({ colorScheme })

    test('the overview has no accessibility violations', async ({ page }) => {
      // Firefox crashes its page ("Page crashed") on this one in CI; the other examples still run there.
      test.skip(({ browserName }) => browserName === 'firefox', 'Firefox page crash in CI, see the comment')
      await page.goto('/')
      // The preview draws a slide once it is near the viewport.
      await page.locator('#example-report').scrollIntoViewIfNeeded()
      await expect(page.locator('#example-report [data-pptx-slide]').first()).toBeVisible()
      await page.locator('#example-report').getByRole('button', { name: 'View source' }).click()
      expect(await audit(page)).toEqual([])
    })

    test('every example opens its source without accessibility violations', async ({ page }) => {
      // Opening every source makes the page large, and axe is slow on it in Firefox.
      test.setTimeout(60_000)
      await page.goto('/')
      for (const id of EXAMPLES) {
        const card = page.locator(`#${id}`)
        await card.scrollIntoViewIfNeeded()
        await card.getByRole('button', { name: 'View source' }).click()
        await expect(card.getByRole('tab').first()).toBeVisible()
      }
      expect(await audit(page)).toEqual([])
    })

    test("arrow keys move between an example's source files", async ({ page }) => {
      await page.goto('/')
      const card = page.locator('#example-report')
      await card.scrollIntoViewIfNeeded()
      await card.getByRole('button', { name: 'View source' }).click()
      const tabs = card.getByRole('tab')
      await expect(tabs).not.toHaveCount(1)
      const count = await tabs.count()
      await tabs.first().focus()
      await page.keyboard.press('ArrowRight')
      await expect(tabs.nth(1)).toBeFocused()
      await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
      await expect(tabs.nth(1)).toHaveAttribute('tabindex', '0')
      await expect(tabs.first()).toHaveAttribute('tabindex', '-1')
      await expect(card.getByRole('tabpanel')).toHaveAttribute('aria-labelledby', /-tab-1$/)
      await page.keyboard.press('ArrowLeft')
      await expect(tabs.first()).toBeFocused()
      await page.keyboard.press('ArrowLeft')
      await expect(tabs.nth(count - 1)).toBeFocused()
    })

    test('the report generator has no accessibility violations', async ({ page }) => {
      await page.goto('/#generator')
      await expect(page.locator('.generator-preview [data-pptx-preview-slide]')).toHaveCount(6, { timeout: 15_000 })
      // Slides are drawn near the viewport, so scroll to the first one before auditing them.
      await page.locator('.generator-preview [data-pptx-preview-slide]').first().scrollIntoViewIfNeeded()
      await expect(page.locator('.generator-preview [data-pptx-slide]').first()).toBeVisible()
      expect(await audit(page)).toEqual([])
    })

    test('the importer has no accessibility violations', async ({ page }) => {
      await page.goto('/#import')
      await page.locator('[data-import-sample]').click()
      await expect(page.locator('[data-import-summary]')).toBeVisible({ timeout: 15_000 })
      expect(await audit(page)).toEqual([])
    })
  })
}
