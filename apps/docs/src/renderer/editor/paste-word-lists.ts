/**
 * Lists copied from Word. Word writes each item as a paragraph whose number is
 * typed text (marked `mso-list:Ignore`), names its list and level in the
 * paragraph's `mso-list` property, and describes the levels in `@list` rules of
 * the style sheet. The items become list-item blocks of a list of their own.
 */
import type { CustomNumberingLevel } from '@genoffice/docx-engine'
import { numberPresetLevels } from '../list-presets'

const ITEM = /mso-list:\s*(l\d+)\s+level([1-9])\s+(lfo\d+)/i
const LEVEL = /@list\s+(l\d+):level([1-9])\s*\{([^}]*)\}/gi

/** Word's names for number formats; a level that names none counts 1, 2, 3 */
const FORMATS: Record<string, string> = {
  bullet: 'bullet',
  'alpha-lower': 'lowerLetter',
  'alpha-upper': 'upperLetter',
  'roman-lower': 'lowerRoman',
  'roman-upper': 'upperRoman',
  'arabic-leading-zero': 'decimalZero',
}

const TWIPS: Record<string, number> = { pt: 20, in: 1440, cm: 1440 / 2.54 }

/** A CSS string or escape as the text it stands for: `"%1\)"` is `%1)`, `\F0B7` a symbol font's bullet */
function cssText(value: string): string {
  return value
    .trim()
    .replace(/^(["'])([\s\S]*)\1$/, '$2')
    .replace(/\\(?:([0-9a-f]{4,6})\s?|([\s\S]))/gi, (_, code: string, char: string) => {
      if (!code) return char
      const point = parseInt(code, 16)
      // CSS reads a number beyond Unicode as the replacement character
      return String.fromCodePoint(point > 0x10ffff ? 0xfffd : point)
    })
}

function levelOf(rule: string, ilvl: number): CustomNumberingLevel {
  const read = (name: string) =>
    new RegExp(`(?:^|[;\\s])${name}:([^;]+)`, 'i').exec(rule)?.[1]?.trim()
  const twips = (name: string) => {
    const length = /^(-?[\d.]+)(pt|in|cm)$/.exec(read(name) ?? '')
    return length ? Math.round(Number(length[1]) * TWIPS[length[2]!]!) : undefined
  }
  const preset = numberPresetLevels('decimal', '%1.')[ilvl]!
  const numFmt = FORMATS[read('mso-level-number-format')?.toLowerCase() ?? ''] ?? 'decimal'
  const text = read('mso-level-text')
  const start = Number(read('mso-level-start-at'))
  const hanging = -(twips('text-indent') ?? 0)
  const font = read('font-family')
  return {
    ...preset,
    numFmt,
    ...(text ? { lvlText: cssText(text) } : {}),
    ...(start > 1 ? { start } : {}),
    indentLeft: twips('margin-left') ?? preset.indentLeft,
    ...(hanging > 0 ? { hanging } : {}),
    ...(numFmt === 'bullet' && font ? { font: cssText(font) } : {}),
  }
}

/** the list a pasted item belongs to, until the paste is in the document and the list is made */
export interface PastedList {
  key: string
  levels: CustomNumberingLevel[]
}

/**
 * The attribute that carries a PastedList from the cleaned HTML to the parsed item.
 * Its name is new in every session, so HTML from elsewhere cannot hold it.
 */
export const PASTED_LIST = `data-pasted-list-${crypto.randomUUID()}`

/**
 * Word's clipboard HTML with its list paragraphs as list items, each naming the
 * list it belongs to. A list the style sheet does not describe stays as it is,
 * and so does a numbered heading.
 */
export function wordLists(html: string): string {
  const rules = new Map<string, CustomNumberingLevel[]>()
  for (const [, list, level, rule] of html.matchAll(LEVEL)) {
    const ilvl = Number(level) - 1
    const levels = rules.get(list!) ?? numberPresetLevels('decimal', '%1.')
    levels[ilvl] = levelOf(rule!, ilvl)
    rules.set(list!, levels)
  }
  if (rules.size === 0) return html
  const doc = new window.DOMParser().parseFromString(html, 'text/html')
  for (const para of doc.body.querySelectorAll('p[style*="mso-list"]')) {
    const found = ITEM.exec(para.getAttribute('style')!)
    const levels = found && rules.get(found[1]!)
    if (!levels) continue
    for (const label of para.querySelectorAll('[style*="mso-list"]')) label.remove()
    const ilvl = Number(found[2]) - 1
    const kind = levels[ilvl]!.numFmt === 'bullet' ? 'bullet' : 'ordered'
    const list: PastedList = { key: `${found[1]} ${found[3]}`, levels }
    const item = doc.createElement('div')
    item.className = `doc-li doc-li-${kind}`
    item.setAttribute('style', para.getAttribute('style')!)
    item.setAttribute('data-para', JSON.stringify({ kind, ilvl }))
    item.setAttribute(PASTED_LIST, JSON.stringify(list))
    item.append(...para.childNodes)
    para.replaceWith(item)
  }
  return doc.body.innerHTML
}
