/**
 * A new presentation as PowerPoint starts one: 16:9, the Office theme, a slide
 * master whose placeholders and text styles the layouts inherit, PowerPoint's
 * eleven layouts, and one Title Slide waiting for its title.
 *
 * createBlankPptx stays the empty canvas that converters and generators fill.
 */
import JSZip from 'jszip'
import { createBlankPptx } from './blank'
import { LAYOUT_REL_TYPE } from './layout'

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LAYOUT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml'
/** Zip entries carry a date; a fixed one makes the same deck the same bytes. */
const DATE = new Date(Date.UTC(1980, 0, 1))

type Box = [x: number, y: number, cx: number, cy: number]

/** What one list level of a placeholder changes about the master's text style. */
interface Level {
  size: number
  bold?: boolean
  align?: 'ctr' | 'r'
  /** No bullet and no indent, as captions and subtitles have */
  plain?: boolean
  muted?: boolean
}

interface Shape {
  name: string
  /** Attributes of <p:ph> */
  ph: string
  box: Box
  body?: string
  levels?: Level[]
  text: string
}

interface Layout {
  name: string
  type: string
  shapes: Shape[]
}

const LEVELS = ['Second level', 'Third level', 'Fourth level', 'Fifth level']
const paragraph = (text: string, level = 0) =>
  `<a:p>${level ? `<a:pPr lvl="${level}"/>` : ''}<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`
const OUTLINE = [
  paragraph('Click to edit Master text styles'),
  ...LEVELS.map((text, i) => paragraph(text, i + 1)),
].join('')
const CAPTION = paragraph('Click to edit Master text styles')
const HEADING = paragraph('Click to edit Master title style')

const MUTED =
  '<a:solidFill><a:schemeClr val="tx1"><a:tint val="75000"/></a:schemeClr></a:solidFill>'

function levelXml(level: Level, index: number): string {
  const indent = level.plain ? ` marL="${index * 457200}" indent="0"` : ''
  const align = level.align ? ` algn="${level.align}"` : ''
  return (
    `<a:lvl${index + 1}pPr${indent}${align}>${level.plain ? '<a:buNone/>' : ''}` +
    `<a:defRPr sz="${level.size}"${level.bold ? ' b="1"' : ''}>${level.muted ? MUTED : ''}</a:defRPr>` +
    `</a:lvl${index + 1}pPr>`
  )
}

function shapeXml(shape: Shape, id: number): string {
  const [x, y, cx, cy] = shape.box
  const levels = shape.levels?.length
    ? `<a:lstStyle>${shape.levels.map(levelXml).join('')}</a:lstStyle>`
    : '<a:lstStyle/>'
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${shape.name} ${id - 1}"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${shape.ph}/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></p:spPr>` +
    `<p:txBody>${shape.body ? shape.body : '<a:bodyPr/>'}${levels}${shape.text}</p:txBody></p:sp>`
  )
}

const tree = (shapes: string) =>
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  `<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes}</p:spTree>`

const FIELD = (type: string, text: string) =>
  `<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="${type}"><a:rPr lang="en-US"/><a:t>${text}</a:t></a:fld></a:p>`
const FOOTERS: Shape[] = [
  {
    name: 'Date Placeholder',
    ph: 'type="dt" sz="half" idx="10"',
    box: [838200, 6356350, 2743200, 365125],
    text: '<a:p><a:endParaRPr lang="en-US"/></a:p>',
  },
  {
    name: 'Footer Placeholder',
    ph: 'type="ftr" sz="quarter" idx="11"',
    box: [4038600, 6356350, 4114800, 365125],
    text: '<a:p><a:endParaRPr lang="en-US"/></a:p>',
  },
  {
    name: 'Slide Number Placeholder',
    ph: 'type="sldNum" sz="quarter" idx="12"',
    box: [8610600, 6356350, 2743200, 365125],
    text: FIELD('slidenum', '‹#›'),
  },
]

const title = (box: Box, rest: Partial<Shape> = {}): Shape => ({
  name: 'Title',
  ph: 'type="title"',
  box,
  text: HEADING,
  ...rest,
})
const content = (idx: number, box: Box, rest: Partial<Shape> = {}): Shape => ({
  name: 'Content Placeholder',
  ph: `${idx === 1 ? '' : 'sz="half" '}idx="${idx}"`,
  box,
  text: OUTLINE,
  ...rest,
})
const caption = (idx: number, box: Box, rest: Partial<Shape> = {}): Shape => ({
  name: 'Text Placeholder',
  ph: `type="body" ${idx === 1 ? '' : 'sz="half" '}idx="${idx}"`,
  box,
  text: CAPTION,
  ...rest,
})
/** The nine levels of a plain text, first to last size. */
const plain = (sizes: number[], rest: Partial<Level> = {}): Level[] =>
  Array.from({ length: 9 }, (_, i) => ({
    size: sizes[Math.min(i, sizes.length - 1)]!,
    plain: true,
    ...rest,
  }))

const BOTTOM = '<a:bodyPr anchor="b"/>'
const VERTICAL = '<a:bodyPr vert="eaVert"/>'
const TITLE: Box = [838200, 365125, 10515600, 1325563]
const BODY: Box = [838200, 1825625, 10515600, 4351338]
const SIDE: Box = [839788, 457200, 3932237, 1600200]
const NOTE: Box = [839788, 2057400, 3932237, 3811588]
const MAIN: Box = [5183188, 987425, 6172200, 4873625]

const LAYOUTS: Layout[] = [
  {
    name: 'Title Slide',
    type: 'title',
    shapes: [
      title([1524000, 1122363, 9144000, 2387600], {
        ph: 'type="ctrTitle"',
        body: BOTTOM,
        levels: [{ size: 6000, align: 'ctr' }],
      }),
      {
        name: 'Subtitle',
        ph: 'type="subTitle" idx="1"',
        box: [1524000, 3602038, 9144000, 1655762],
        levels: plain([2400, 2000, 1800, 1600], { align: 'ctr' }),
        text: paragraph('Click to edit Master subtitle style'),
      },
    ],
  },
  { name: 'Title and Content', type: 'obj', shapes: [title(TITLE), content(1, BODY)] },
  {
    name: 'Section Header',
    type: 'secHead',
    shapes: [
      title([831850, 1709738, 10515600, 2852737], { body: BOTTOM, levels: [{ size: 6000 }] }),
      caption(1, [831850, 4589463, 10515600, 1500187], {
        levels: plain([2400, 2000, 1800, 1600], { muted: true }),
      }),
    ],
  },
  {
    name: 'Two Content',
    type: 'twoObj',
    shapes: [
      title(TITLE),
      content(1, [838200, 1825625, 5181600, 4351338], { ph: 'sz="half" idx="1"' }),
      content(2, [6172200, 1825625, 5181600, 4351338]),
    ],
  },
  {
    name: 'Comparison',
    type: 'twoTxTwoObj',
    shapes: [
      title([839788, 365125, 10515600, 1325563]),
      caption(1, [839788, 1681163, 5157787, 823912], {
        body: BOTTOM,
        levels: plain([2400, 2000, 1800, 1600], { bold: true }),
      }),
      content(2, [839788, 2505075, 5157787, 3684588]),
      caption(3, [6172200, 1681163, 5183188, 823912], {
        body: BOTTOM,
        levels: plain([2400, 2000, 1800, 1600], { bold: true }),
      }),
      content(4, [6172200, 2505075, 5183188, 3684588]),
    ],
  },
  { name: 'Title Only', type: 'titleOnly', shapes: [title(TITLE)] },
  { name: 'Blank', type: 'blank', shapes: [] },
  {
    name: 'Content with Caption',
    type: 'objTx',
    shapes: [
      title(SIDE, { body: BOTTOM, levels: [{ size: 3200 }] }),
      content(1, MAIN, { levels: [3200, 2800, 2400, 2000, 2000].map((size) => ({ size })) }),
      caption(2, NOTE, { levels: plain([1600, 1400, 1200, 1000]) }),
    ],
  },
  {
    name: 'Picture with Caption',
    type: 'picTx',
    shapes: [
      title(SIDE, { body: BOTTOM, levels: [{ size: 3200 }] }),
      {
        name: 'Picture Placeholder',
        ph: 'type="pic" idx="1"',
        box: MAIN,
        levels: plain([3200, 2800, 2400, 2000]),
        text: '<a:p><a:endParaRPr lang="en-US"/></a:p>',
      },
      caption(2, NOTE, { levels: plain([1600, 1400, 1200, 1000]) }),
    ],
  },
  {
    name: 'Title and Vertical Text',
    type: 'vertTx',
    shapes: [
      title(TITLE),
      caption(1, BODY, {
        name: 'Vertical Text Placeholder',
        ph: 'type="body" orient="vert" idx="1"',
        body: VERTICAL,
        text: OUTLINE,
      }),
    ],
  },
  {
    name: 'Vertical Title and Text',
    type: 'vertTitleAndTx',
    shapes: [
      title([8724900, 365125, 2628900, 5811838], {
        name: 'Vertical Title',
        ph: 'type="title" orient="vert"',
        body: VERTICAL,
      }),
      caption(1, [838200, 365125, 7734300, 5811838], {
        name: 'Vertical Text Placeholder',
        ph: 'type="body" orient="vert" idx="1"',
        body: VERTICAL,
        text: OUTLINE,
      }),
    ],
  },
]

const layoutXml = (layout: Layout) =>
  XMLDECL +
  `<p:sldLayout ${NS} type="${layout.type}" preserve="1"><p:cSld name="${layout.name}">` +
  tree([...layout.shapes, ...FOOTERS].map((shape, i) => shapeXml(shape, i + 2)).join('')) +
  '</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'

const FONT = (kind: 'mj' | 'mn') =>
  '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>' +
  `<a:latin typeface="+${kind}-lt"/><a:ea typeface="+${kind}-ea"/><a:cs typeface="+${kind}-cs"/>`
const FLOW = 'algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"'

const TITLE_STYLE =
  `<p:titleStyle><a:lvl1pPr ${FLOW}><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>` +
  '<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>' +
  `<a:defRPr sz="4400" kern="1200">${FONT('mj')}</a:defRPr></a:lvl1pPr></p:titleStyle>`
const BODY_STYLE = `<p:bodyStyle>${Array.from({ length: 9 }, (_, i) => {
  const size = [2800, 2400, 2000, 1800][Math.min(i, 3)]!
  return (
    `<a:lvl${i + 1}pPr marL="${228600 + i * 457200}" indent="-228600" ${FLOW}>` +
    `<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${i ? 500 : 1000}"/></a:spcBef>` +
    '<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/><a:buChar char="•"/>' +
    `<a:defRPr sz="${size}" kern="1200">${FONT('mn')}</a:defRPr></a:lvl${i + 1}pPr>`
  )
}).join('')}</p:bodyStyle>`
const PLAIN_STYLE =
  '<a:defPPr><a:defRPr lang="en-US"/></a:defPPr>' +
  Array.from(
    { length: 9 },
    (_, i) =>
      `<a:lvl${i + 1}pPr marL="${i * 457200}" ${FLOW}>` +
      `<a:defRPr sz="1800" kern="1200">${FONT('mn')}</a:defRPr></a:lvl${i + 1}pPr>`,
  ).join('')

const INSETS = 'vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"'
const FOOTER_ALIGN = [undefined, 'ctr', 'r'] as const
const MASTER_SHAPES: Shape[] = [
  title(TITLE, {
    name: 'Title Placeholder',
    body: `<a:bodyPr ${INSETS} anchor="ctr"><a:normAutofit/></a:bodyPr>`,
  }),
  caption(1, BODY, {
    body: `<a:bodyPr ${INSETS}><a:normAutofit/></a:bodyPr>`,
    text: OUTLINE,
  }),
  ...FOOTERS.map((shape, i) => ({
    ...shape,
    ph: shape.ph.replace(/idx="\d+"/, `idx="${i + 2}"`),
    body: `<a:bodyPr ${INSETS} anchor="ctr"/>`,
    levels: [{ size: 1200, align: FOOTER_ALIGN[i], muted: true }],
  })),
]

const masterXml = () =>
  XMLDECL +
  `<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` +
  tree(MASTER_SHAPES.map((shape, i) => shapeXml(shape, i + 2)).join('')) +
  '</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
  `<p:sldLayoutIdLst>${LAYOUTS.map((_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldLayoutIdLst>` +
  `<p:txStyles>${TITLE_STYLE}${BODY_STYLE}<p:otherStyle>${PLAIN_STYLE}</p:otherStyle></p:txStyles></p:sldMaster>`

const relsXml = (rels: Array<[type: string, target: string]>) =>
  `${XMLDECL}<Relationships xmlns="${RELS}">` +
  rels
    .map(
      ([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${type}" Target="${target}"/>`,
    )
    .join('') +
  '</Relationships>'

const emptyShape = (name: string, ph: string, id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr><p:spPr/>` +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
const SLIDE =
  `${XMLDECL}<p:sld ${NS}><p:cSld>` +
  tree(
    emptyShape('Title', 'type="ctrTitle"', 2) +
      emptyShape('Subtitle', 'type="subTitle" idx="1"', 3),
  ) +
  '</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'

/** The bytes of a new presentation; the same on every call. */
export async function createNewPptx(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await createBlankPptx())
  const edit = async (path: string, change: (xml: string) => string) =>
    zip.file(path, change(await zip.file(path)!.async('string')))
  await edit('[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      `${LAYOUTS.slice(1)
        .map(
          (_, i) =>
            `<Override PartName="/ppt/slideLayouts/slideLayout${i + 2}.xml" ContentType="${LAYOUT_TYPE}"/>`,
        )
        .join('')}</Types>`,
    ),
  )
  await edit('ppt/presentation.xml', (xml) =>
    xml.replace(
      '</p:presentation>',
      `<p:defaultTextStyle>${PLAIN_STYLE}</p:defaultTextStyle></p:presentation>`,
    ),
  )
  // The blank canvas leads with this editor's own accent; a new file has the Office colours.
  await edit('ppt/theme/theme1.xml', (xml) =>
    xml
      .replace(/(<a:accent1>).*?(<\/a:accent1>)/, '$1<a:srgbClr val="4472C4"/>$2')
      .replace(/(<a:accent5>).*?(<\/a:accent5>)/, '$1<a:srgbClr val="5B9BD5"/>$2'),
  )
  zip.file('ppt/slides/slide1.xml', SLIDE)
  zip.file('ppt/slideMasters/slideMaster1.xml', masterXml())
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    relsXml([
      ...LAYOUTS.map((_, i): [string, string] => [
        LAYOUT_REL_TYPE,
        `../slideLayouts/slideLayout${i + 1}.xml`,
      ]),
      [`${DOC_RELS}/theme`, '../theme/theme1.xml'],
    ]),
  )
  LAYOUTS.forEach((layout, i) => {
    zip.file(`ppt/slideLayouts/slideLayout${i + 1}.xml`, layoutXml(layout))
    zip.file(
      `ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`,
      relsXml([[`${DOC_RELS}/slideMaster`, '../slideMasters/slideMaster1.xml']]),
    )
  })
  zip.forEach((_, entry) => (entry.date = DATE))
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
