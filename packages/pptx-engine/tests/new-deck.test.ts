import { describe, it, expect } from 'vitest'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  createNewPptx,
  insertSlideWithLayout,
  listSlideLayouts,
  openPptx,
  savePptx,
  type TextElement,
} from '../src/index'

describe('createNewPptx', () => {
  it('starts as PowerPoint does: a title slide and the eleven layouts', async () => {
    const opened = await openPptx(await createNewPptx())
    expect(listSlideLayouts(opened.archive).map((layout) => layout.name)).toEqual([
      'Title Slide',
      'Title and Content',
      'Section Header',
      'Two Content',
      'Comparison',
      'Title Only',
      'Blank',
      'Content with Caption',
      'Picture with Caption',
      'Title and Vertical Text',
      'Vertical Title and Text',
    ])
    const shapes = opened.deck.slides[0]!.elements as TextElement[]
    expect(shapes.map((shape) => shape.placeholder)).toEqual(['ctrTitle', 'subTitle'])
    expect(shapes[0]!.transform.offset).toEqual({
      x: 1524000,
      y: 1122363,
      cx: 9144000,
      cy: 2387600,
    })
  })

  it('a slide of a layout keeps its placeholders and the master text after saving', async () => {
    const opened = await openPptx(await createNewPptx())
    const layout = listSlideLayouts(opened.archive).find((l) => l.name === 'Title and Content')!
    insertSlideWithLayout(opened, 0, layout.path)
    const slide = opened.deck.slides[1]!
    const size = (shape: TextElement) => shape.text!.paragraphs[0]!.runs[0]!.fontSize
    // what is typed into it has the layout's size before it is saved too
    expect((slide.elements as TextElement[]).map(size)).toEqual([44, 28])
    for (const shape of slide.elements as TextElement[]) {
      shape.text = { paragraphs: [{ runs: [{ text: 'Plan' }] }] }
      shape.dirty = true
    }
    const again = await openPptx(await savePptx(opened))
    const [head, body] = again.deck.slides[1]!.elements as TextElement[]
    expect([size(head!), size(body!)]).toEqual([44, 28])
    expect(body!.text!.paragraphs[0]!.bullet).toMatchObject({ type: 'char', char: '•' })
  })

  it('the texts under the captions of Comparison look like text, not like captions', async () => {
    const opened = await openPptx(await createNewPptx())
    const layout = listSlideLayouts(opened.archive).find((l) => l.name === 'Comparison')!
    insertSlideWithLayout(opened, 0, layout.path)
    const shapes = opened.deck.slides[1]!.elements as TextElement[]
    const runs = shapes.map((shape) => shape.text!.paragraphs[0]!.runs[0]!)
    expect(runs.map((run) => run.fontSize)).toEqual([44, 24, 28, 24, 28])
    expect(runs.map((run) => !!run.bold)).toEqual([false, true, false, true, false])
  })

  it.skipIf(!xmllintAvailable() && !process.env.CI)('is valid OOXML', async () => {
    expect(await validatePptx(await createNewPptx())).toEqual([])
  })

  it('is the same file every time', async () => {
    expect(await createNewPptx()).toEqual(await createNewPptx())
  })
})
