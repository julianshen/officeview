/** The assistant beside a viewer in each language: it takes the viewer's language, and its text fits. */
import { expect, test } from '@playwright/test'
import { english } from '../../packages/assistant/src/ui/i18n/english'
import de from '../../packages/assistant/src/ui/i18n/locales/de'
import es from '../../packages/assistant/src/ui/i18n/locales/es'
import ja from '../../packages/assistant/src/ui/i18n/locales/ja'
import ko from '../../packages/assistant/src/ui/i18n/locales/ko'
import zhCN from '../../packages/assistant/src/ui/i18n/locales/zh-CN'
import zhTW from '../../packages/assistant/src/ui/i18n/locales/zh-TW'
import type { AssistantMessages } from '../../packages/assistant/src/ui/i18n/types'
import { buildPptxDeck } from '../../src/testdata/ooxml-builders'
import { layoutFaults } from './layout-faults'

const TABLES: Record<string, AssistantMessages> = { 'en-US': english, 'zh-CN': zhCN, 'zh-TW': zhTW, ja, ko, de, es }
const deck = () => buildPptxDeck({ slides: Array.from({ length: 3 }, () => ({ shapes: [{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide' }] }] }] })) })

for (const [tag, table] of Object.entries(TABLES)) for (const placement of ['docked', 'floating']) for (const width of placement === 'docked' ? [1300] : [1300, 375])
  test(`${tag}, ${placement}, ${width} px`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 })
    await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => route.fulfill({ body: Buffer.from(await deck()), contentType: 'application/octet-stream' }))
    await page.goto(`/src/debug/assistant-chrome.html?${new URLSearchParams({ src: '/__fixtures/Deck.pptx', locale: tag, placement })}`)
    await page.locator(`[data-ov-instance][data-ov-locale="${tag}"]`).waitFor()
    await page.locator('[data-ov-instance] canvas').first().waitFor()
    if (placement === 'floating') await page.getByRole('button', { name: table['pencil.idle'], exact: true }).click()
    const input = page.getByRole('textbox', { name: table['ui.messageTo']({ title: table['ui.title'] }, undefined as never) })
    await input.fill('steps')
    await input.press('Enter')
    await expect(page.getByRole('button', { name: table['ui.start'] })).toBeVisible()
    await expect(page.getByRole('log')).toContainText(table['step.goFailedSlide']({ n: 99, why: table['why.noPage'] }, undefined as never))
    // The panel follows its last line; a full log scrolls, and nothing runs out sideways.
    expect(await page.getByRole('log').evaluate((log) => log.scrollWidth - log.clientWidth)).toBe(0)
    const faults = await layoutFaults(page)
    expect(faults).toEqual([])
    if (process.env.OV_SHOTS) await page.screenshot({ path: `${process.env.OV_SHOTS}/assistant-${tag}-${placement}-${width}.png` })
    await page.getByRole('button', { name: table['ui.notNow'], exact: true }).click()
    await expect(page.getByRole('log')).toContainText(table['step.showDeclined'])
  })
