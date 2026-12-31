import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  applyPageNumType,
  applySectionSettings,
  applyTitlePg,
  PAGE_MARK,
  parseDocx,
  readSections,
  removeHfReference,
  saveDocx,
  sectionSettingsFromXml,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

const BODY = '<w:p><w:r><w:t>body</w:t></w:r></w:p>'
const HEADER_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
const FOOTER_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

const hdrPart = (text: string) =>
  `${XML_DECL}<w:hdr ${W_NS}><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:hdr>`
const ftrPart = (text: string) =>
  `${XML_DECL}<w:ftr ${W_NS}><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:ftr>`

const REL = (id: string, kind: 'header' | 'footer', target: string) =>
  `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${target}"/>`

async function zipText(bytes: Uint8Array, path: string): Promise<string | null> {
  const zip = await JSZip.loadAsync(bytes)
  const file = zip.file(path)
  return file ? file.async('string') : null
}

describe('header/footer reference quote styles and element forms', () => {
  it('resolves single-quoted default/first/even references', async () => {
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels:
        REL('rId80', 'header', 'header1.xml') +
        REL('rId81', 'header', 'header2.xml') +
        REL('rId82', 'header', 'header3.xml'),
      extraParts: [
        { path: 'word/header1.xml', xml: hdrPart('DEFAULT'), contentType: HEADER_TYPE },
        { path: 'word/header2.xml', xml: hdrPart('FIRST'), contentType: HEADER_TYPE },
        { path: 'word/header3.xml', xml: hdrPart('EVEN'), contentType: HEADER_TYPE },
      ],
      sectPrExtra:
        "<w:headerReference w:type='default' r:id='rId80'/>" +
        "<w:headerReference w:type='first' r:id='rId81'/>" +
        "<w:headerReference w:type='even' r:id='rId82'/>" +
        '<w:titlePg/>',
    })
    const parsed = await parseDocx(bytes)
    expect(parsed.headerText).toBe('DEFAULT')
    expect(parsed.headerFirst?.text).toBe('FIRST')
    expect(parsed.headerEven?.text).toBe('EVEN')
  })

  it('resolves empty-element-pair references (LibreOffice form)', async () => {
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels:
        REL('rId83', 'header', 'header1.xml') +
        REL('rId84', 'footer', 'footer1.xml') +
        REL('rId85', 'header', 'header2.xml'),
      extraParts: [
        { path: 'word/header1.xml', xml: hdrPart('PAIR_HEADER'), contentType: HEADER_TYPE },
        { path: 'word/footer1.xml', xml: ftrPart('PAIR_FOOTER'), contentType: FOOTER_TYPE },
        { path: 'word/header2.xml', xml: hdrPart('PAIR_EVEN'), contentType: HEADER_TYPE },
      ],
      sectPrExtra:
        '<w:headerReference w:type="default" r:id="rId83"></w:headerReference>' +
        '<w:footerReference w:type="default" r:id="rId84"></w:footerReference>' +
        "<w:headerReference w:type='even' r:id='rId85'></w:headerReference>",
    })
    const parsed = await parseDocx(bytes)
    expect(parsed.headerText).toBe('PAIR_HEADER')
    expect(parsed.footerText).toBe('PAIR_FOOTER')
    expect(parsed.headerEven?.text).toBe('PAIR_EVEN')
  })

  it('treats a single-quoted w:type="odd" and an untyped pair form as the default part', async () => {
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels: REL('rId86', 'header', 'header1.xml') + REL('rId87', 'header', 'header2.xml'),
      extraParts: [
        { path: 'word/header1.xml', xml: hdrPart('ODD_DEFAULT'), contentType: HEADER_TYPE },
        { path: 'word/header2.xml', xml: hdrPart('UNTYPED_DEFAULT'), contentType: HEADER_TYPE },
      ],
      sectPrExtra: "<w:headerReference w:type='odd' r:id='rId86'/>",
    })
    expect((await parseDocx(bytes)).headerText).toBe('ODD_DEFAULT')

    const untyped = await buildDocx({
      bodyXml: BODY,
      extraRels: REL('rId87', 'header', 'header2.xml'),
      extraParts: [
        { path: 'word/header2.xml', xml: hdrPart('UNTYPED_DEFAULT'), contentType: HEADER_TYPE },
      ],
      sectPrExtra: '<w:headerReference r:id="rId87"></w:headerReference>',
    })
    expect((await parseDocx(untyped)).headerText).toBe('UNTYPED_DEFAULT')
  })

  it('keeps editing a single-quoted default header pointed at its own part', async () => {
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels: REL('rId88', 'header', 'header1.xml'),
      extraParts: [{ path: 'word/header1.xml', xml: hdrPart('BEFORE'), contentType: HEADER_TYPE }],
      sectPrExtra: "<w:headerReference w:type='default' r:id='rId88'/>",
    })
    const saved = await saveDocx(await parseDocx(bytes), [{ kind: 'original', docxIndex: 0 }], {
      header: { text: 'AFTER' },
    })
    expect(await zipText(saved, 'word/header1.xml')).toContain('AFTER')
    expect((await parseDocx(saved)).headerText).toBe('AFTER')
  })

  it('carries a PAGE field through a single-quoted reference', async () => {
    const pageFieldFooter =
      `${XML_DECL}<w:ftr ${W_NS}><w:p>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>7</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
      '</w:p></w:ftr>'
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels: REL('rId89', 'footer', 'footer1.xml'),
      extraParts: [{ path: 'word/footer1.xml', xml: pageFieldFooter, contentType: FOOTER_TYPE }],
      sectPrExtra: "<w:footerReference w:type='default' r:id='rId89'></w:footerReference>",
    })
    const parsed = await parseDocx(bytes)
    expect(parsed.footerText).toBe(PAGE_MARK)
    expect(parsed.footerHasPageNumber).toBe(true)
  })

  it('removing the default reference leaves a single-quoted first-page reference intact', async () => {
    const bytes = await buildDocx({
      bodyXml: BODY,
      extraRels: REL('rId90', 'header', 'header1.xml') + REL('rId91', 'header', 'header2.xml'),
      extraParts: [
        { path: 'word/header1.xml', xml: hdrPart('DEFAULT'), contentType: HEADER_TYPE },
        { path: 'word/header2.xml', xml: hdrPart('FIRST'), contentType: HEADER_TYPE },
      ],
      sectPrExtra:
        "<w:headerReference w:type='default' r:id='rId90'/>" +
        "<w:headerReference w:type='first' r:id='rId91'/>" +
        '<w:titlePg/>',
    })
    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    const saved = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
      sectionHfUnlink: [
        {
          lastBlockIndex: sections[sections.length - 1].lastBlockIndex,
          kind: 'header',
          variant: 'default',
        },
      ],
    })
    const reparsed = await parseDocx(saved)
    expect(reparsed.headerText).toBeNull()
    expect(reparsed.headerFirst?.text).toBe('FIRST')
  })

  it('saves a two-section document with paired headerReference, footerReference, section and Relationship tags without doubling or corrupting XML', async () => {
    const breakSectPr =
      '<w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId80"></w:headerReference>' +
      '<w:footerReference w:type="default" r:id="rId81"></w:footerReference>' +
      '<w:pgSz w:w="11906" w:h="16838"></w:pgSz>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"></w:pgMar>' +
      '<w:cols w:space="720"></w:cols>' +
      '<w:docGrid w:linePitch="360"></w:docGrid>' +
      '</w:sectPr>'
    const raw = await buildDocx({
      bodyXml:
        `<w:p><w:pPr>${breakSectPr}</w:pPr><w:r><w:t>Section 1</w:t></w:r></w:p>` +
        '<w:p><w:r><w:t>Section 2</w:t></w:r></w:p>',
      extraRels:
        REL('rId80', 'header', 'header1.xml') +
        REL('rId81', 'footer', 'footer1.xml') +
        REL('rId82', 'header', 'header2.xml') +
        REL('rId83', 'footer', 'footer2.xml'),
      extraParts: [
        { path: 'word/header1.xml', xml: hdrPart('NORTH'), contentType: HEADER_TYPE },
        { path: 'word/footer1.xml', xml: ftrPart('NORTH_FTR'), contentType: FOOTER_TYPE },
        { path: 'word/header2.xml', xml: hdrPart('SOUTH'), contentType: HEADER_TYPE },
        { path: 'word/footer2.xml', xml: ftrPart('SOUTH_FTR'), contentType: FOOTER_TYPE },
      ],
      sectPrExtra:
        '<w:headerReference w:type="default" r:id="rId82"></w:headerReference>' +
        '<w:footerReference w:type="default" r:id="rId83"></w:footerReference>',
    })
    // Convert all Relationship, pgSz, and pgMar tags to paired form
    const zip = await JSZip.loadAsync(raw)
    const rels = (await zip.file('word/_rels/document.xml.rels')!.async('string')).replace(
      /<Relationship\b([^>]*?)\/>/g,
      '<Relationship$1></Relationship>',
    )
    const doc = (await zip.file('word/document.xml')!.async('string'))
      .replace(/<w:pgSz\b([^>]*?)\/>/g, '<w:pgSz$1></w:pgSz>')
      .replace(/<w:pgMar\b([^>]*?)\/>/g, '<w:pgMar$1></w:pgMar>')
    zip.file('word/_rels/document.xml.rels', rels)
    zip.file('word/document.xml', doc)
    const bytes = await zip.generateAsync({ type: 'uint8array' })

    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    expect(sections).toHaveLength(2)

    const saved = await saveDocx(
      parsed,
      [
        { kind: 'original', docxIndex: 0 },
        { kind: 'original', docxIndex: 1 },
      ],
      {
        sectionHf: [
          {
            lastBlockIndex: sections[0].lastBlockIndex,
            kind: 'header',
            variant: 'default',
            hf: { text: 'NORTH EDITED' },
          },
        ],
        sectionHfUnlink: [
          {
            lastBlockIndex: sections[1].lastBlockIndex,
            kind: 'header',
            variant: 'default',
          },
          {
            lastBlockIndex: sections[1].lastBlockIndex,
            kind: 'footer',
            variant: 'default',
          },
        ],
        section: {
          ...sections[1].settings,
          marginLeft: 1800,
          pageBorder: true,
        },
      },
    )

    const savedDoc = await zipText(saved, 'word/document.xml')
    expect(savedDoc).not.toBeNull()
    // Section 1 keeps exactly one headerReference (updated in place on header1.xml) and one footerReference
    // Section 2 had both default references unlinked, so neither remains
    expect(savedDoc!.match(/<w:headerReference\b/g)).toHaveLength(1)
    expect(savedDoc!.match(/<w:footerReference\b/g)).toHaveLength(1)
    // Section 1 keeps its untouched original paired pgSz; Section 2 (edited via options.section)
    // rewrites pgSz without leaving a stray </w:pgSz> or doubling w:pgMar.
    expect(savedDoc!).not.toContain('/><\/w:pgSz>')
    expect(savedDoc!.match(/<w:pgSz\b/g)).toHaveLength(2)
    expect(savedDoc!.match(/<w:pgMar\b/g)).toHaveLength(2)
    expect(savedDoc!).toContain('<w:pgBorders')
    expect(await zipText(saved, 'word/header1.xml')).toContain('NORTH EDITED')
    expect(await zipText(saved, 'word/header3.xml')).toBeNull()

    const reparsed = await parseDocx(saved)
    const reparsedSections = readSections(reparsed)
    expect(reparsedSections[0].headerRefs.default).toBe('rId80')
    expect(reparsedSections[1].headerRefs.default).toBeUndefined()
    expect(reparsedSections[1].footerRefs.default).toBeUndefined()
    expect(reparsedSections[1].settings.marginLeft).toBe(1800)
    expect(reparsedSections[1].settings.pageBorder).toBe(true)

    // Paired w:pgSz / w:pgMar / w:cols inside applySectionSettings directly
    const editedSect = applySectionSettings(breakSectPr, {
      ...sectionSettingsFromXml(breakSectPr),
      pageWidth: 12240,
      marginTop: 1080,
      colSpace: 540,
    })
    expect(editedSect).not.toContain('</w:pgSz>')
    expect(editedSect).not.toContain('</w:pgMar>')
    expect(editedSect.match(/<w:pgMar\b/g)).toHaveLength(1)
    expect(editedSect).toContain('w:space="540"')

    // Paired reference inside w:sectPrChange is preserved when removing the live reference
    const tracked =
      '<w:sectPr><w:headerReference w:type="default" r:id="rId80"></w:headerReference>' +
      '<w:sectPrChange w:id="1" w:author="a"><w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rId79"></w:headerReference>' +
      '</w:sectPr></w:sectPrChange></w:sectPr>'
    const unlinked = removeHfReference(tracked, 'header', 'default')
    expect(unlinked).not.toContain('rId80')
    expect(unlinked).toContain('rId79')

    // Tracked-only w:bidi, w:cols w:num="2" and typed w:docGrid in w:sectPrChange
    // must not leak into the live sectPr when a margin changes.
    const trackedSetup =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
      '<w:sectPrChange w:id="2" w:author="a"><w:sectPr>' +
      '<w:cols w:num="2" w:space="720"/><w:bidi/><w:docGrid w:type="lines" w:linePitch="360"/>' +
      '</w:sectPr></w:sectPrChange></w:sectPr>'
    const liveOnly = applySectionSettings(trackedSetup, {
      ...sectionSettingsFromXml(trackedSetup),
      marginLeft: 1800,
    })
    expect(liveOnly).toBe(trackedSetup.replace('w:left="1440"', 'w:left="1800"'))

    // applyTitlePg / applyPageNumType on a self-closing <w:sectPr/> expand it into a pair
    expect(applyTitlePg('<w:sectPr/>', true)).toBe('<w:sectPr><w:titlePg/></w:sectPr>')
    expect(applyPageNumType('<w:sectPr/>', 'upperRoman', 3)).toBe(
      '<w:sectPr><w:pgNumType w:fmt="upperRoman" w:start="3"/></w:sectPr>',
    )

    // applyTitlePg / applyPageNumType on a sectPr with w:sectPrChange insert into the live part only
    const trackedTitle =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:titlePg/>' +
      '<w:sectPrChange w:id="3" w:author="a"><w:sectPr><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr></w:sectPrChange></w:sectPr>'
    expect(applyTitlePg(trackedTitle, true)).toBe(trackedTitle)
    const withPgNum = applyPageNumType(trackedTitle, 'lowerRoman', 2)
    expect(withPgNum).toContain(
      '<w:pgNumType w:fmt="lowerRoman" w:start="2"/><w:titlePg/><w:sectPrChange',
    )
  })
})
