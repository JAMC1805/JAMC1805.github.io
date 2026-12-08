const encoder = new TextEncoder()
const esc = (value) => String(value ?? '').replace(/[&<>"']/g, (c) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
function paragraph(text, style) {
  const properties = style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''
  const lines = String(text ?? '').split(/\r?\n/)
  return `<w:p>${properties}<w:r>${lines.map((line, i) => `${i ? '<w:br/>' : ''}<w:t xml:space="preserve">${esc(line)}</w:t>`).join('')}</w:r></w:p>`
}
function crc32(bytes) {
  let value = 0xffffffff
  for (const byte of bytes) {
    value ^= byte
    for (let bit = 0; bit < 8; bit++) value = (value >>> 1) ^ ((value & 1) ? 0xedb88320 : 0)
  }
  return (value ^ 0xffffffff) >>> 0
}
function zip(entries) {
  const pieces = [], directory = []
  let offset = 0, directorySize = 0
  for (const [filename, content] of entries) {
    const name = encoder.encode(filename), data = encoder.encode(content), crc = crc32(data)
    const local = new Uint8Array(30 + name.length), view = new DataView(local.buffer)
    view.setUint32(0, 0x04034b50, true); view.setUint16(4, 20, true)
    view.setUint16(6, 0x0800, true); view.setUint16(12, 0x0021, true)
    view.setUint32(14, crc, true); view.setUint32(18, data.length, true); view.setUint32(22, data.length, true)
    view.setUint16(26, name.length, true); local.set(name, 30)
    pieces.push(local, data)
    const central = new Uint8Array(46 + name.length), cv = new DataView(central.buffer)
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true)
    cv.setUint16(8, 0x0800, true); cv.setUint16(14, 0x0021, true)
    cv.setUint32(16, crc, true); cv.setUint32(20, data.length, true); cv.setUint32(24, data.length, true)
    cv.setUint16(28, name.length, true); cv.setUint32(42, offset, true); central.set(name, 46)
    directory.push(central); directorySize += central.length; offset += local.length + data.length
  }
  const end = new Uint8Array(22), ev = new DataView(end.buffer)
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, entries.length, true); ev.setUint16(10, entries.length, true)
  ev.setUint32(12, directorySize, true); ev.setUint32(16, offset, true)
  const result = new Uint8Array(offset + directorySize + end.length)
  let cursor = 0
  for (const piece of [...pieces, ...directory, end]) { result.set(piece, cursor); cursor += piece.length }
  return result
}
export function buildResponseDocx(guide, answers = {}, identity = {}, exportedAt = new Date()) {
  const title = `Respuestas de estudio de la clase ${guide.number}`
  const completed = guide.questions.filter(q => String(answers[q.id] ?? '').trim()).length
  let body = paragraph(title, 'Title') + paragraph(guide.courseName || 'Historia de la Filosofía III') + paragraph(guide.title)
  body += paragraph(`Nombre: ${identity.name || 'Sin indicar'}`) + paragraph(`Grupo: ${identity.group || 'Sin indicar'}`)
  body += paragraph(`Guía: ${guide.courseCode || 'HFIII'}-${String(guide.number).padStart(2, '0')}. Revisión: ${guide.revisedAt}.`)
  body += paragraph(`Fecha de exportación: ${new Intl.DateTimeFormat('es', {dateStyle:'long',timeStyle:'short'}).format(exportedAt)}.`)
  body += paragraph(`Respuestas con texto: ${completed} de ${guide.questions.length}. Revisión y calificación a cargo del profesor.`)
  for (const [i, question] of guide.questions.entries()) {
    body += paragraph(`Pregunta ${i + 1}`, 'Heading1') + paragraph(question.text)
    body += paragraph(`Lectura relacionada: ${question.readingHeading}. PDF de la clase, página ${question.page}.`)
    body += paragraph(`Referencia: ${question.readingUrl}`)
    body += paragraph(String(answers[question.id] ?? '').trim() || 'Sin respuesta registrada.')
  }
  body += paragraph('Material de la clase', 'Heading1') + paragraph(guide.classUrl)
  const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const document = declaration + `<w:document xmlns:w="${ns}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
  const styles = declaration + `<w:styles xmlns:w="${ns}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:lang w:val="es-ES"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/><w:widowControl/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:after="180"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`
  const relationships = declaration + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  const documentRels = declaration + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
  const types = declaration + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
  return zip([['[Content_Types].xml', types],['_rels/.rels', relationships],['word/document.xml', document],['word/styles.xml', styles],['word/_rels/document.xml.rels', documentRels]])
}
