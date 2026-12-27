import { escapeXml } from "./xml"
import { encodeUtf8, zipOfdEntries } from "./zip"

export interface CreateOfdTextSpec {
  text: string
  xMm?: number
  yMm?: number
  widthMm?: number
  heightMm?: number
  sizeMm?: number
  fontFamily?: string
  color?: string
}

export interface CreateOfdPageSpec {
  widthMm?: number
  heightMm?: number
  texts?: ReadonlyArray<string | CreateOfdTextSpec>
}

export interface CreateOfdDocumentSpec {
  docId?: string
  title?: string
  author?: string
  subject?: string
  creationDate?: string
  widthMm?: number
  heightMm?: number
  pages?: readonly CreateOfdPageSpec[]
}

function parseColorRgbTriplet(color: string | undefined): string {
  if (!color) return "0 0 0"
  const trimmed = color.trim()
  const hexMatch = /^#?([0-9a-f]{6})$/iu.exec(trimmed)
  if (hexMatch) {
    const hex = hexMatch[1]!
    const r = Number.parseInt(hex.slice(0, 2), 16)
    const g = Number.parseInt(hex.slice(2, 4), 16)
    const b = Number.parseInt(hex.slice(4, 6), 16)
    return `${r} ${g} ${b}`
  }
  const shortHex = /^#?([0-9a-f]{3})$/iu.exec(trimmed)
  if (shortHex) {
    const h = shortHex[1]!
    const r = Number.parseInt(h[0]! + h[0]!, 16)
    const g = Number.parseInt(h[1]! + h[1]!, 16)
    const b = Number.parseInt(h[2]! + h[2]!, 16)
    return `${r} ${g} ${b}`
  }
  if (/^\d{1,3}\s+\d{1,3}\s+\d{1,3}$/u.test(trimmed)) return trimmed
  return "0 0 0"
}

function fmtMm(n: number): string {
  return String(Number(n.toFixed(3)))
}

/**
 * Create a clean-room GB/T 33190-2016 OFD ZIP archive (`Uint8Array`) from an
 * optional declarative specification. With no arguments, emits a valid 1-page
 * blank A4 (210mm × 297mm) OFD document.
 */
export function createOfdDocument(spec: CreateOfdDocumentSpec = {}): Uint8Array {
  const defaultW = typeof spec.widthMm === "number" && spec.widthMm > 0 ? spec.widthMm : 210
  const defaultH = typeof spec.heightMm === "number" && spec.heightMm > 0 ? spec.heightMm : 297
  const pages = spec.pages && spec.pages.length > 0 ? spec.pages : [{}]

  const fontIdByFamily = new Map<string, string>()
  let nextId = 1
  const allocId = (): string => String(nextId++)

  const getFontId = (family: string | undefined): string => {
    const name = family?.trim() || "SimSun"
    const existing = fontIdByFamily.get(name)
    if (existing) return existing
    const id = allocId()
    fontIdByFamily.set(name, id)
    return id
  }

  // Reserve default font ID first so font IDs are compact and predictable.
  getFontId("SimSun")

  const entries: Record<string, Uint8Array> = {}
  const pageEntriesXml: string[] = []

  for (let pIdx = 0; pIdx < pages.length; pIdx += 1) {
    const pSpec = pages[pIdx]!
    const pageW = typeof pSpec.widthMm === "number" && pSpec.widthMm > 0 ? pSpec.widthMm : defaultW
    const pageH = typeof pSpec.heightMm === "number" && pSpec.heightMm > 0 ? pSpec.heightMm : defaultH
    const pageId = allocId()
    const layerId = allocId()
    const pageLoc = `Pages/Page_${pIdx}/Content.xml`
    pageEntriesXml.push(`<ofd:Page ID="${pageId}" BaseLoc="${pageLoc}"/>`)

    const objectsXml: string[] = []
    const texts = pSpec.texts ?? []
    let cursorY = 20

    for (const item of texts) {
      const textSpec: CreateOfdTextSpec = typeof item === "string" ? { text: item } : item
      const objId = allocId()
      const fontId = getFontId(textSpec.fontFamily)
      const sizeMm = typeof textSpec.sizeMm === "number" && textSpec.sizeMm > 0 ? textSpec.sizeMm : 4
      const xMm = typeof textSpec.xMm === "number" ? textSpec.xMm : 20
      const yMm = typeof textSpec.yMm === "number" ? textSpec.yMm : cursorY
      const widthMm = typeof textSpec.widthMm === "number" && textSpec.widthMm > 0
        ? textSpec.widthMm
        : Math.max(10, pageW - xMm * 2)
      const heightMm = typeof textSpec.heightMm === "number" && textSpec.heightMm > 0
        ? textSpec.heightMm
        : Math.max(6, sizeMm * 2)
      const rgb = parseColorRgbTriplet(textSpec.color)
      const baselineY = Number((sizeMm * 1.15).toFixed(3))
      objectsXml.push(
        `<ofd:TextObject ID="${objId}" Boundary="${fmtMm(xMm)} ${fmtMm(yMm)} ${fmtMm(widthMm)} ${fmtMm(heightMm)}" Font="${fontId}" Size="${fmtMm(sizeMm)}">`
        + `<ofd:FillColor Value="${rgb}"/>`
        + `<ofd:TextCode X="0" Y="${baselineY}">${escapeXml(textSpec.text)}</ofd:TextCode>`
        + `</ofd:TextObject>`,
      )
      cursorY = yMm + heightMm + 4
    }

    const contentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">`
      + `<ofd:Area><ofd:PhysicalBox>0 0 ${fmtMm(pageW)} ${fmtMm(pageH)}</ofd:PhysicalBox></ofd:Area>`
      + `<ofd:Content><ofd:Layer ID="${layerId}" Type="Body">${objectsXml.join("")}</ofd:Layer></ofd:Content>`
      + `</ofd:Page>`
    entries[`Doc_0/${pageLoc}`] = encodeUtf8(contentXml)
  }

  const fontsXml = [...fontIdByFamily.entries()]
    .map(([name, id]) => `<ofd:Font ID="${id}" FontName="${escapeXml(name)}" FamilyName="${escapeXml(name)}"/>`)
    .join("")
  entries["Doc_0/PublicRes.xml"] = encodeUtf8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res"><ofd:Fonts>${fontsXml}</ofd:Fonts></ofd:Res>`,
  )

  entries["Doc_0/Document.xml"] = encodeUtf8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">`
    + `<ofd:CommonData>`
    + `<ofd:MaxUnitID>${nextId}</ofd:MaxUnitID>`
    + `<ofd:PageArea><ofd:PhysicalBox>0 0 ${fmtMm(defaultW)} ${fmtMm(defaultH)}</ofd:PhysicalBox></ofd:PageArea>`
    + `<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>`
    + `</ofd:CommonData>`
    + `<ofd:Pages>${pageEntriesXml.join("")}</ofd:Pages>`
    + `</ofd:Document>`,
  )

  const docId = spec.docId?.trim() || "urn:uuid:00000000-0000-4000-8000-000000000001"
  const creationDate = spec.creationDate?.trim() || new Date().toISOString().slice(0, 10)
  const infoParts = [
    `<ofd:DocID>${escapeXml(docId)}</ofd:DocID>`,
    ...(spec.title ? [`<ofd:Title>${escapeXml(spec.title)}</ofd:Title>`] : []),
    ...(spec.author ? [`<ofd:Author>${escapeXml(spec.author)}</ofd:Author>`] : []),
    ...(spec.subject ? [`<ofd:Subject>${escapeXml(spec.subject)}</ofd:Subject>`] : []),
    `<ofd:CreationDate>${escapeXml(creationDate)}</ofd:CreationDate>`,
  ]
  entries["OFD.xml"] = encodeUtf8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">`
    + `<ofd:DocBody><ofd:DocInfo>${infoParts.join("")}</ofd:DocInfo>`
    + `<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody>`
    + `</ofd:OFD>`,
  )

  return zipOfdEntries(entries)
}
