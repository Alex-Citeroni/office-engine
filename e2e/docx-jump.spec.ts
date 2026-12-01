import { expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { useBrowser, viewer, type Viewer } from './harness'

// Find and the outline scroll to their target, then select it once the scroll has come to rest, some frames later.
// What the reader does in the document meanwhile comes first: the late selection is dropped, and the next key typed
// goes where the reader put the caret, instead of replacing the word found.

useBrowser()

const TARGET = 'alpha TARGETWORD omega'

async function open(): Promise<Viewer> {
  const blob = await parasToDocx([
    { runs: [{ text: 'Start here' }] },
    { runs: [{ text: TARGET }] },
    { runs: [{ text: 'NEIGHBOR line' }] },
    ...Array.from({ length: 300 }, (_, i) => ({ runs: [{ text: `Filler ${i + 1}` }] })),
    { heading: 1, runs: [{ text: 'Far heading' }] },
    { runs: [{ text: 'After the heading' }] },
  ])
  const v = await viewer({ editable: true })
  await v.page.evaluate((bytes) => window.__setProps({ src: new Uint8Array(bytes), name: 'jump.docx' }), [...new Uint8Array(await blob.arrayBuffer())])
  await v.ready('docx')
  return v
}

/** every animation frame `ms` late (a busy machine), or on time again with 0 */
async function slowFrames(v: Viewer, ms: number) {
  await v.page.evaluate((ms) => {
    const w = window as unknown as { __raf?: typeof requestAnimationFrame }
    w.__raf ??= window.requestAnimationFrame.bind(window)
    const raf = w.__raf
    window.requestAnimationFrame = ms ? (cb) => raf(() => setTimeout(() => cb(performance.now()), ms)) : raf
  }, ms)
}

async function find(v: Viewer, q: string) {
  await v.btn('Find & replace').click()
  const input = v.page.locator('.de-find input[aria-label="Find"]')
  await input.fill(q)
  await v.page.locator('.de-find-count', { hasText: '1' }).waitFor()
  return input
}

for (const how of ['clicked', 'put by the host'] as const) {
  test(`a caret ${how} in the text while Find is on its way stays where it is put`, async () => {
    const v = await open()
    await find(v, 'TARGETWORD')
    await slowFrames(v, 1000)
    await v.page.keyboard.press('Enter')
    if (how === 'clicked') {
      const at = await v.page.evaluate(() => {
        const root = document.querySelector('.de-pages')!
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          const i = n.textContent!.indexOf('NEIGHBOR')
          if (i < 0) continue
          const r = document.createRange()
          r.setStart(n, i + 'NEIGHBOR'.length)
          r.collapse(true)
          const box = r.getBoundingClientRect()
          return { x: box.left, y: box.top + box.height / 2 }
        }
        return null
      })
      expect(at).not.toBeNull()
      await v.page.mouse.click(at!.x, at!.y)
    } else await v.selectText('NEIGHBOR', 'end')
    // Find's late selection would come within this, and the keys typed next would replace the word
    await v.page.waitForTimeout(3500)
    await slowFrames(v, 0)
    await v.page.keyboard.type('XY')
    await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('XY'))
    const text = await v.pagesText()
    expect(text).toContain(TARGET)
    expect(text).toContain('NEIGHBORXY line')
    expect(v.errors).toEqual([])
  })
}

test('with nothing done meanwhile, Find still selects what it found, however late the frames', async () => {
  const v = await open()
  await find(v, 'TARGETWORD')
  await slowFrames(v, 300)
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => getSelection()?.toString() === 'TARGETWORD', null, { timeout: 10_000 })
  expect(v.errors).toEqual([])
})

test('the outline puts the caret at the heading it scrolled to, from a caret pages above', async () => {
  const v = await open()
  await v.selectText('Start here', 'start')
  await v.btn('Document outline').click()
  await v.page.locator('.de-outline-item', { hasText: 'Far heading' }).click()
  await v.page.waitForFunction(() => getSelection()?.anchorNode?.parentElement?.closest('[data-pa]')?.textContent === 'Far heading', null, { timeout: 10_000 })
  await v.page.keyboard.type('Z')
  await v.page.waitForFunction(() => document.querySelector('.de-pages')?.textContent?.includes('ZFar heading'))
  expect(v.errors).toEqual([])
})
