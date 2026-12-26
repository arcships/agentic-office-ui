/**
 * Pure-browser GB/T 33190-2016 minimal OFD archive builder for demo routes.
 * Uses uncompressed ZIP (store method 0) with standard IEEE 802.3 CRC-32 so
 * the demo requires zero extra binary fixtures or external dependencies.
 */

const textEncoder = new TextEncoder()

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let i = 0; i < 256; i += 1) {
    let c = i
    for (let j = 0; j < 8; j += 1) {
      c = (c & 1) !== 0 ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1)
    }
    table[i] = c >>> 0
  }
  return table
})()

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff
  for (let i = 0; i < bytes.byteLength; i += 1) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8)
  }
  return (crc ^ 0xffffffff) >>> 0
}

function buildStoredZip(entries: Array<{ name: string; content: string }>): Uint8Array {
  const encodedEntries = entries.map((entry) => {
    const nameBytes = textEncoder.encode(entry.name)
    const dataBytes = textEncoder.encode(entry.content)
    return { nameBytes, dataBytes, crc: crc32(dataBytes) }
  })

  let localSize = 0
  let centralSize = 0
  for (const e of encodedEntries) {
    localSize += 30 + e.nameBytes.byteLength + e.dataBytes.byteLength
    centralSize += 46 + e.nameBytes.byteLength
  }

  const out = new Uint8Array(localSize + centralSize + 22)
  const view = new DataView(out.buffer)
  let localOffset = 0
  const offsets: number[] = []

  for (const e of encodedEntries) {
    offsets.push(localOffset)
    view.setUint32(localOffset, 0x04034b50, true)
    view.setUint16(localOffset + 4, 20, true)
    view.setUint16(localOffset + 6, 0x0800, true) // UTF-8
    view.setUint16(localOffset + 8, 0, true) // STORE
    view.setUint16(localOffset + 10, 0, true)
    view.setUint16(localOffset + 12, 0x599a, true)
    view.setUint32(localOffset + 14, e.crc, true)
    view.setUint32(localOffset + 18, e.dataBytes.byteLength, true)
    view.setUint32(localOffset + 22, e.dataBytes.byteLength, true)
    view.setUint16(localOffset + 26, e.nameBytes.byteLength, true)
    view.setUint16(localOffset + 28, 0, true)
    out.set(e.nameBytes, localOffset + 30)
    out.set(e.dataBytes, localOffset + 30 + e.nameBytes.byteLength)
    localOffset += 30 + e.nameBytes.byteLength + e.dataBytes.byteLength
  }

  const centralStart = localOffset
  let centralOffset = centralStart
  encodedEntries.forEach((e, idx) => {
    view.setUint32(centralOffset, 0x02014b50, true)
    view.setUint16(centralOffset + 4, 20, true)
    view.setUint16(centralOffset + 6, 20, true)
    view.setUint16(centralOffset + 8, 0x0800, true)
    view.setUint16(centralOffset + 10, 0, true)
    view.setUint16(centralOffset + 12, 0, true)
    view.setUint16(centralOffset + 14, 0x599a, true)
    view.setUint32(centralOffset + 16, e.crc, true)
    view.setUint32(centralOffset + 20, e.dataBytes.byteLength, true)
    view.setUint32(centralOffset + 24, e.dataBytes.byteLength, true)
    view.setUint16(centralOffset + 28, e.nameBytes.byteLength, true)
    view.setUint16(centralOffset + 30, 0, true)
    view.setUint16(centralOffset + 32, 0, true)
    view.setUint16(centralOffset + 34, 0, true)
    view.setUint16(centralOffset + 36, 0, true)
    view.setUint32(centralOffset + 38, 0, true)
    view.setUint32(centralOffset + 42, offsets[idx], true)
    out.set(e.nameBytes, centralOffset + 46)
    centralOffset += 46 + e.nameBytes.byteLength
  })

  view.setUint32(centralOffset, 0x06054b50, true)
  view.setUint16(centralOffset + 4, 0, true)
  view.setUint16(centralOffset + 6, 0, true)
  view.setUint16(centralOffset + 8, encodedEntries.length, true)
  view.setUint16(centralOffset + 10, encodedEntries.length, true)
  view.setUint32(centralOffset + 12, centralSize, true)
  view.setUint32(centralOffset + 16, centralStart, true)
  view.setUint16(centralOffset + 20, 0, true)

  return out
}

export function createDemoOfdSampleBytes(title = "GB/T 33190-2016 OFD Demo Document"): Uint8Array {
  return buildStoredZip([
    {
      name: "OFD.xml",
      content: `<?xml version="1.0" encoding="UTF-8"?><ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD"><ofd:DocBody><ofd:DocInfo><ofd:DocID>demo-ofd-sample</ofd:DocID><ofd:Title>${title}</ofd:Title></ofd:DocInfo><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody></ofd:OFD>`,
    },
    {
      name: "Doc_0/Document.xml",
      content: `<?xml version="1.0" encoding="UTF-8"?><ofd:Document xmlns:ofd="http://www.ofdspec.org/2016"><ofd:CommonData><ofd:MaxUnitID>100</ofd:MaxUnitID><ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea><ofd:PublicRes>PublicRes.xml</ofd:PublicRes></ofd:CommonData><ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/><ofd:Page ID="2" BaseLoc="Pages/Page_1/Content.xml"/></ofd:Pages></ofd:Document>`,
    },
    {
      name: "Doc_0/PublicRes.xml",
      content: `<?xml version="1.0" encoding="UTF-8"?><ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res"><ofd:Fonts><ofd:Font ID="2" FontName="Microsoft YaHei" FamilyName="Microsoft YaHei"/></ofd:Fonts></ofd:Res>`,
    },
    {
      name: "Doc_0/Pages/Page_0/Content.xml",
      content: `<?xml version="1.0" encoding="UTF-8"?><ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="10"><ofd:TextObject ID="11" Boundary="20 24 170 12" Font="2" Size="6.5"><ofd:FillColor Value="24 46 84"/><ofd:TextCode X="0" Y="9">OFD 开放版式文档演示（GB/T 33190-2016）</ofd:TextCode></ofd:TextObject><ofd:TextObject ID="12" Boundary="20 44 170 10" Font="2" Size="4.2"><ofd:FillColor Value="32 32 32"/><ofd:TextCode X="0" Y="7">支持无签章原位编辑、批注、增量导出与标准 PDF 转换。</ofd:TextCode></ofd:TextObject><ofd:PathObject ID="13" Boundary="20 62 170 1.5" Stroke="true" Fill="false" LineWidth="0.8"><ofd:StrokeColor Value="185 28 28"/><ofd:AbbreviatedData>M 0 0 L 170 0</ofd:AbbreviatedData></ofd:PathObject><ofd:TextObject ID="14" Boundary="20 74 170 10" Font="2" Size="4.0"><ofd:FillColor Value="0 0 0"/><ofd:TextCode X="0" Y="7">请上传任意本地 .ofd 文件以检验电子发票、红头公文或印章结构。</ofd:TextCode></ofd:TextObject></ofd:Layer></ofd:Content></ofd:Page>`,
    },
    {
      name: "Doc_0/Pages/Page_1/Content.xml",
      content: `<?xml version="1.0" encoding="UTF-8"?><ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="20"><ofd:TextObject ID="21" Boundary="20 24 170 12" Font="2" Size="6.0"><ofd:FillColor Value="24 46 84"/><ofd:TextCode X="0" Y="8">第 2 页：矢量路径与导出校验</ofd:TextCode></ofd:TextObject><ofd:PathObject ID="22" Boundary="20 48 120 40" Stroke="true" Fill="true" LineWidth="0.6"><ofd:StrokeColor Value="32 96 196"/><ofd:FillColor Value="228 240 255"/><ofd:AbbreviatedData>M 0 20 Q 30 0 60 20 Q 90 40 120 20 L 120 40 L 0 40 C</ofd:AbbreviatedData></ofd:PathObject></ofd:Layer></ofd:Content></ofd:Page>`,
    },
  ])
}
