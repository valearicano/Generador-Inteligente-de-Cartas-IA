import ExcelJS from 'exceljs';
import PizZip from 'pizzip';
import type { ClientType } from '../src/shared/types.ts';

/**
 * Generates authentic, visually distinct institutional .docx templates (PREMIUM vs PREFERENTE)
 * strictly for automated verification tests and optional user sample downloads.
 *
 * - PREMIUM: Deep Institutional Navy (#1B365D) + Antique Gold (#B8860B) header banner,
 *   structured executive reference table, header & footer, and formal signature block.
 * - PREFERENTE: Deep Corporate Emerald-Slate (#0F5132) + Dark Slate (#1E3A34) header banner,
 *   distinct typography accent, structured reference table, header & footer, and signature block.
 *
 * Note: Intentionally includes a split XML run inside {{NUMERO_EXPEDIENTE}} in the header
 * and repeated occurrences in the body to verify run-splitting resilience.
 */
export function buildInstitutionalSampleDocx(type: ClientType): Buffer {
  const isPremium = type === 'PREMIUM';
  const primaryHex = isPremium ? '1B365D' : '0F5132';
  const accentHex = isPremium ? 'B8860B' : '2E7D6F';
  const softFillHex = isPremium ? 'F4F6FA' : 'F1F8F5';
  const segmentTitle = isPremium ? 'BANCA Y ATENCIÓN PREMIUM' : 'ATENCIÓN CLIENTE PREFERENTE';
  const divisionName = isPremium
    ? 'DIRECCIÓN DE RELACIÓN PATRIMONIAL PREMIUM'
    : 'GERENCIA DE SERVICIO PREFERENTE';
  const footerLine = isPremium
    ? 'Documento institucional confidencial · Banca Premium · Línea Directa Ejecutiva'
    : 'Documento institucional confidencial · Segmento Preferente · Atención Especializada';

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/>
        <w:color w:val="1F2937"/>
        <w:sz w:val="21"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="120" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
</w:styles>`;

  // Header intentionally splits {{NUMERO_EXPEDIENTE}} across multiple <w:r> runs
  const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="9360" w:type="dxa"/>
      <w:tblBorders>
        <w:bottom w:val="single" w:sz="18" w:space="0" w:color="${accentHex}"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tr>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="6200" w:type="dxa"/>
          <w:shd w:val="clear" w:color="auto" w:fill="${primaryHex}"/>
          <w:tcMar>
            <w:top w:w="180" w:type="dxa"/>
            <w:bottom w:w="180" w:type="dxa"/>
            <w:left w:w="220" w:type="dxa"/>
            <w:right w:w="220" w:type="dxa"/>
          </w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:spacing w:after="40"/></w:pPr>
          <w:r>
            <w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="24"/></w:rPr>
            <w:t>${segmentTitle}</w:t>
          </w:r>
        </w:p>
        <w:p>
          <w:pPr><w:spacing w:after="0"/></w:pPr>
          <w:r>
            <w:rPr><w:color w:val="E2E8F0"/><w:sz w:val="16"/></w:rPr>
            <w:t>${divisionName}</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr>
          <w:tcW w:w="3160" w:type="dxa"/>
          <w:shd w:val="clear" w:color="auto" w:fill="${primaryHex}"/>
          <w:vAlign w:val="center"/>
          <w:tcMar>
            <w:top w:w="160" w:type="dxa"/>
            <w:bottom w:w="160" w:type="dxa"/>
            <w:left w:w="160" w:type="dxa"/>
            <w:right w:w="220" w:type="dxa"/>
          </w:tcMar>
        </w:tcPr>
        <w:p>
          <w:pPr><w:jc w:val="right"/><w:spacing w:after="20"/></w:pPr>
          <w:r>
            <w:rPr><w:color w:val="CBD5E1"/><w:sz w:val="15"/></w:rPr>
            <w:t>EXPEDIENTE OFICIAL</w:t>
          </w:r>
        </w:p>
        <w:p>
          <w:pPr><w:jc w:val="right"/><w:spacing w:after="0"/></w:pPr>
          <w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="20"/></w:rPr><w:t>{{NUMERO_</w:t></w:r>
          <w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="20"/></w:rPr><w:t>EXPEDIENTE}}</w:t></w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
  <w:p><w:pPr><w:spacing w:after="80"/></w:pPr></w:p>
</w:hdr>`;

  const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="${accentHex}"/></w:pBdr>
      <w:jc w:val="center"/>
      <w:spacing w:before="80" w:after="0"/>
    </w:pPr>
    <w:r>
      <w:rPr><w:color w:val="64748B"/><w:sz w:val="16"/></w:rPr>
      <w:t>${footerLine} · Ref: {{NUMERO_EXPEDIENTE}}</w:t>
    </w:r>
  </w:p>
</w:ftr>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9360" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="16" w:space="0" w:color="${primaryHex}"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="9360" w:type="dxa"/>
            <w:shd w:val="clear" w:color="auto" w:fill="${softFillHex}"/>
            <w:tcMar>
              <w:top w:w="140" w:type="dxa"/>
              <w:bottom w:w="140" w:type="dxa"/>
              <w:left w:w="220" w:type="dxa"/>
              <w:right w:w="220" w:type="dxa"/>
            </w:tcMar>
          </w:tcPr>
          <w:p>
            <w:pPr><w:spacing w:after="60"/></w:pPr>
            <w:r><w:rPr><w:b/><w:color w:val="${primaryHex}"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">Número de Expediente: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:color w:val="0F172A"/><w:sz w:val="19"/></w:rPr><w:t>{{NUMERO_EXPEDIENTE}}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:after="60"/></w:pPr>
            <w:r><w:rPr><w:b/><w:color w:val="${primaryHex}"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">Titular / Cliente: </w:t></w:r>
            <w:r><w:rPr><w:color w:val="0F172A"/><w:sz w:val="19"/></w:rPr><w:t>{{NOMBRE_CLIENTE}}</w:t></w:r>
          </w:p>
          <w:p>
            <w:pPr><w:spacing w:after="0"/></w:pPr>
            <w:r><w:rPr><w:b/><w:color w:val="${primaryHex}"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">Asunto: </w:t></w:r>
            <w:r><w:rPr><w:b/><w:color w:val="${accentHex}"/><w:sz w:val="20"/></w:rPr><w:t>{{SUBTITULO}}</w:t></w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:spacing w:before="260" w:after="140"/></w:pPr>
      <w:r><w:rPr><w:color w:val="1F2937"/><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">Estimado(a) </w:t></w:r>
      <w:r><w:rPr><w:b/><w:color w:val="${primaryHex}"/><w:sz w:val="21"/></w:rPr><w:t>{{NOMBRE_CLIENTE}}</w:t></w:r>
      <w:r><w:rPr><w:color w:val="1F2937"/><w:sz w:val="21"/></w:rPr><w:t>:</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>
      <w:r><w:rPr><w:color w:val="1F2937"/><w:sz w:val="21"/></w:rPr><w:t>{{RESPUESTA}}</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr><w:spacing w:before="220" w:after="120"/></w:pPr>
      <w:r><w:rPr><w:color w:val="334155"/><w:sz w:val="20"/></w:rPr><w:t>Para cualquier consulta adicional relacionada con el expediente {{NUMERO_EXPEDIENTE}}, ponemos a su disposición nuestros canales oficiales de atención.</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr><w:spacing w:before="280" w:after="40"/></w:pPr>
      <w:r><w:rPr><w:color w:val="475569"/><w:sz w:val="20"/></w:rPr><w:t>Atentamente,</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:before="200" w:after="20"/></w:pPr>
      <w:r><w:rPr><w:b/><w:color w:val="${primaryHex}"/><w:sz w:val="21"/></w:rPr><w:t>Dirección Institucional de Atención al Cliente</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:spacing w:after="0"/></w:pPr>
      <w:r><w:rPr><w:color w:val="${accentHex}"/><w:sz w:val="18"/></w:rPr><w:t>${divisionName}</w:t></w:r>
    </w:p>

    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId2"/>
      <w:footerReference w:type="default" r:id="rId3"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1800" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const zip = new PizZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/header1.xml', headerXml);
  zip.file('word/footer1.xml', footerXml);
  zip.file('word/document.xml', documentXml);

  return zip.generate({ type: 'nodebuffer', compression: 'DEFLATE' }) as Buffer;
}

/**
 * Generates an optional sample Excel workbook matching the expected schema so users
 * can download a clean reference format or test the workflow immediately.
 */
export async function buildSampleExcelBuffer(): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Clientes');

  sheet.columns = [
    { header: 'NUMERO_EXPEDIENTE', key: 'exp', width: 22 },
    { header: 'NOMBRE_CLIENTE', key: 'cli', width: 38 },
    { header: 'TIPO_CLIENTE', key: 'tipo', width: 16 },
    { header: 'SUBTITULO', key: 'sub', width: 36 },
    { header: 'RESPUESTA', key: 'resp', width: 70 },
  ];

  sheet.getRow(1).eachCell((c) => {
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  });

  sheet.addRows([
    {
      exp: '202600101',
      cli: 'María Fernanda Castellanos Mendoza',
      tipo: 'PREMIUM',
      sub: 'Resolución favorable de solicitud patrimonial',
      resp: 'En atención a su solicitud recibida en nuestra unidad ejecutiva, le confirmamos que su requerimiento ha sido dictaminado favorablemente conforme a las condiciones vigentes de su contrato.\n\nEl ajuste correspondiente se verá reflejado en su próximo estado de cuenta dentro de los siguientes cinco días hábiles, sin cargos administrativos adicionales.\n\nAgradecemos la confianza depositada en nuestra institución.',
    },
    {
      exp: '202600102',
      cli: 'Carlos Alberto Domínguez Villalobos',
      tipo: 'PREFERENTE',
      sub: 'Confirmación de actualización de condiciones preferentes',
      resp: 'Le informamos que hemos concluido la revisión integral de su expediente con resultado procedente.\n\nA partir de la fecha de emisión de la presente comunicación, quedan activas las condiciones acordadas para su cuenta del segmento Preferente.\n\nQuedamos atentos ante cualquier duda adicional.',
    },
    {
      exp: '202600103',
      cli: 'Constructora e Inmobiliaria Internacional del Pacífico Sur y Asociados Sociedad Anónima de Capital Variable',
      tipo: 'PREMIUM',
      sub: 'Notificación formal de dictamen corporativo multi-párrafo',
      resp: 'Por medio de la presente comunicamos la resolución definitiva emitida por el comité técnico correspondiente al expediente de referencia.\n\nPrimera consideración: Se validó la totalidad de la documentación presentada en tiempo y forma, acreditando el cumplimiento íntegro de los requisitos normativos.\n\nSegunda consideración: Se autoriza la aplicación inmediata de la bonificación acordada sobre el periodo facturado, manteniendo intactas las garantías vigentes.\n\nTercera consideración: Este documento constituye constancia oficial suficiente para los efectos administrativos que correspondan.',
    },
    {
      exp: '202600104',
      cli: 'Laura Patricia Herrera Soto',
      tipo: 'PREFERENTE',
      sub: 'Respuesta a aclaración de movimientos',
      resp: 'Confirmamos la procedencia de su aclaración. El abono definitivo ha sido aplicado correctamente en su cuenta principal.',
    },
  ]);

  const buf = await wb.xlsx.writeBuffer();
  return Buffer.from(buf);
}
