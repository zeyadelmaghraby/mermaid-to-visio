import { test as base, expect, type Page, type TestInfo } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { CARD_YAML } from '../src/openapi/fixture'
import { PIXEL, SAMPLE_YAML, sampleTemplate } from '../src/wordyaml/fixture'

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const test = base.extend<{ guard: void }>({
  guard: [async ({ page, baseURL }, use) => {
    const problems: string[] = []
    page.on('pageerror', (error) => problems.push(error.message))
    page.on('console', (message) => { if (message.type() === 'error') problems.push(message.text()) })
    page.on('request', (request) => { if (!request.url().startsWith(new URL(baseURL!).origin) && !/^(?:data|blob):/.test(request.url())) problems.push(`request left the app: ${request.url()}`) })
    await use()
    expect(problems, 'No errors and no request outside the app').toEqual([])
  }, { auto: true }],
})
const open = async (page: Page, mode: string) => { await page.goto('./'); await page.getByRole('button', { name: mode, exact: true }).click() }
const save = async (page: Page, button: string, testInfo: TestInfo) => {
  const event = page.waitForEvent('download')
  await page.getByRole('button', { name: button, exact: true }).click()
  const file = await event, path = testInfo.outputPath(file.suggestedFilename())
  await file.saveAs(path)
  return { name: file.suggestedFilename(), buffer: await readFile(path) }
}
const body = async (buffer: Buffer) => (await JSZip.loadAsync(buffer)).file('word/document.xml')!.async('string')
const bundle = async () => { const zip = new JSZip(); zip.file('Billing.yaml', SAMPLE_YAML); zip.file('media/image1.png', PIXEL); return zip.generateAsync({ type: 'nodebuffer' }) }
const shot = async (page: Page, testInfo: TestInfo, name: string) => { const path = testInfo.outputPath(name); await page.screenshot({ path, fullPage: true, animations: 'disabled' }); await testInfo.attach(name, { path, contentType: 'image/png' }) }

test('YAML → Word → YAML → edit → Word keeps the document and uses the template', async ({ page }, testInfo) => {
  await open(page, 'YAML → Word')
  await page.getByLabel('YAML file').setInputFiles({ name: 'Billing.zip', mimeType: 'application/zip', buffer: await bundle() })
  await expect(page.getByRole('status')).toHaveText('YAML opened')
  await page.getByLabel('Word template file').setInputFiles({ name: 'Company.docx', mimeType: DOCX, buffer: Buffer.from(await sampleTemplate()) })
  await expect(page.getByRole('status')).toHaveText('Template ready')
  await expect(page.getByText('Keeps everything before the heading "Sample heading"')).toBeVisible()
  await shot(page, testInfo, 'yaml-to-word.png')
  const word = await save(page, 'Download Word', testInfo), xml = await body(word.buffer)
  expect(word.name).toBe('Billing.docx')
  expect(xml).toContain('Low Level Design')
  expect(xml).not.toMatch(/Sample heading|Stale entry|\{\{title/)
  expect(xml).toContain('w:fill="002060"')
  await expect(page.getByText('The template asks for {{owner}}', { exact: false })).toBeVisible()

  await page.getByRole('button', { name: 'Word → YAML', exact: true }).click()
  await page.getByLabel('Word document file').setInputFiles({ name: 'Billing.docx', mimeType: DOCX, buffer: word.buffer })
  await expect(page.getByRole('status')).toHaveText('YAML ready')
  const converted = page.getByLabel('Converted YAML')
  await expect(converted).toHaveValue(/- heading: Introduction\n/)
  await expect(converted).toHaveValue(/هذا نص عربي مع Billing API داخله/)
  await expect(page.getByText('4 headings / 1 tables / 1 pictures')).toBeVisible()
  await shot(page, testInfo, 'word-to-yaml.png')
  const zip = await JSZip.loadAsync((await save(page, 'Download ZIP', testInfo)).buffer)
  expect(Object.keys(zip.files).filter((name) => /\.(yaml|png)$/.test(name))).toHaveLength(2)
  await page.getByLabel('Put pictures inside the YAML', { exact: false }).check()
  expect((await save(page, 'Download YAML', testInfo)).buffer.toString()).toContain('images:')

  await page.getByRole('button', { name: 'Edit and convert', exact: true }).click()
  const editor = page.getByLabel('YAML source')
  await editor.fill((await editor.inputValue()).replace('Last line.', 'Edited line.'))
  const second = await body((await save(page, 'Download Word', testInfo)).buffer)
  expect(second).toContain('Edited line.')
  expect(second).toContain('<pic:pic')

  // A second hand-over asks before it replaces unsaved edits.
  await page.getByRole('button', { name: 'Word → YAML', exact: true }).click()
  page.once('dialog', (dialog) => void dialog.dismiss())
  await page.getByRole('button', { name: 'Edit and convert', exact: true }).click()
  await page.getByRole('button', { name: 'YAML → Word', exact: true }).click()
  await expect(editor).toHaveValue(/Edited line\./)
})

test('the template is remembered after a reload and can be removed', async ({ page }, testInfo) => {
  await open(page, 'YAML → Word')
  await page.getByLabel('Word template file').setInputFiles({ name: 'Company.docx', mimeType: DOCX, buffer: Buffer.from(await sampleTemplate()) })
  await expect(page.getByRole('status')).toHaveText('Template ready')
  await open(page, 'YAML → Word')
  await expect(page.getByText('Company.docx')).toBeVisible()
  await page.getByRole('button', { name: 'Remove template' }).click()
  await expect(page.getByText('No template chosen: plain layout')).toBeVisible()
  expect(await body((await save(page, 'Download Word', testInfo)).buffer)).toContain('Sample document')
  await open(page, 'YAML → Word')
  await expect(page.getByText('No template chosen: plain layout')).toBeVisible()
})

test('mistakes are explained and block the download', async ({ page }) => {
  await open(page, 'YAML → Word')
  await page.getByLabel('YAML source').fill('title: x\ncontent:\n  - headin: A')
  await expect(page.getByRole('alert')).toContainText('Line 3: This block starts with "headin"')
  await expect(page.getByRole('button', { name: 'Download Word', exact: true })).toBeDisabled()
  await page.getByLabel('Word template file').setInputFiles({ name: 'bad.docx', mimeType: DOCX, buffer: Buffer.from('nope') })
  await expect(page.getByRole('alert')).toContainText('bad.docx is not a valid Word document.')
  await page.getByRole('button', { name: 'Word → YAML', exact: true }).click()
  await page.getByLabel('Word document file').setInputFiles({ name: 'old.doc', mimeType: 'application/msword', buffer: Buffer.from('x') })
  await expect(page.getByRole('alert')).toContainText('Save As → Word Document (.docx)')
})

for (const width of [320, 390, 1024]) {
  test(`both workspaces fit a ${width}px screen`, async ({ page }, testInfo) => {
    await page.setViewportSize({ width, height: 844 })
    for (const mode of ['Word → YAML', 'YAML → Word']) {
      await open(page, mode)
      if (mode === 'YAML → Word') await page.getByLabel('Word template file').setInputFiles({ name: 'Company.docx', mimeType: DOCX, buffer: Buffer.from(await sampleTemplate()) })
      if (mode === 'YAML → Word') await expect(page.getByRole('status')).toHaveText('Template ready')
      await shot(page, testInfo, `${mode.startsWith('Word') ? 'word' : 'yaml'}-${width}.png`)
      expect(await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth)).toBe(0)
      expect(await page.evaluate(() => [...document.querySelectorAll('button')].filter((button) => button.clientWidth && button.scrollWidth > button.clientWidth).map((button) => button.textContent))).toEqual([])
    }
  })
}

test('an API card document becomes OpenAPI and returns to Word', async ({ page }, testInfo) => {
  await open(page, 'YAML → Word')
  await page.getByLabel('YAML file').setInputFiles({ name: 'Library.yaml', mimeType: 'text/yaml', buffer: Buffer.from(CARD_YAML) })
  const cards = await save(page, 'Download Word', testInfo)
  await page.getByRole('button', { name: 'Word → YAML', exact: true }).click()
  await page.getByLabel('Word document file').setInputFiles({ name: 'Library.docx', mimeType: DOCX, buffer: cards.buffer })
  const yaml = page.getByLabel('Converted YAML')
  await expect(yaml).toHaveValue(/^openapi: 3\.0\.3\n/)
  await expect(page.getByText('OpenAPI 3.0 / 3 APIs')).toBeVisible()
  await shot(page, testInfo, 'openapi.png')
  await page.getByLabel('Format').selectOption('document')
  await expect(yaml).toHaveValue(/format: word-yaml\/1/)
  await page.getByLabel('Format').selectOption('openapi')
  await page.getByRole('button', { name: 'Edit and convert', exact: true }).click()
  await expect(page.getByText('OpenAPI / 3 APIs')).toBeVisible()
  const word = await body((await save(page, 'Download Word', testInfo)).buffer)
  expect(word).toContain('API Definition Card')
  expect(word).toContain('LIB:E400031')
})
