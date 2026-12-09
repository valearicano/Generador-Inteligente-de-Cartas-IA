import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import type {
  CanonicalField,
  ClientType,
  TemplateFieldDetection,
  TemplateInfo,
} from '../src/shared/types.ts';

export const CANONICAL_FIELDS: CanonicalField[] = [
  'NUMERO_EXPEDIENTE',
  'NOMBRE_CLIENTE',
  'SUBTITULO',
  'RESPUESTA',
];

export const CANONICAL_MARKERS: Record<CanonicalField, string> = {
  NUMERO_EXPEDIENTE: '{{NUMERO_EXPEDIENTE}}',
  NOMBRE_CLIENTE: '{{NOMBRE_CLIENTE}}',
  SUBTITULO: '{{SUBTITULO}}',
  RESPUESTA: '{{RESPUESTA}}',
};

export interface LetterSubstitutionData {
  NUMERO_EXPEDIENTE: string;
  NOMBRE_CLIENTE: string;
  SUBTITULO: string;
  RESPUESTA: string;
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function encodeXmlEntities(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getRelevantXmlParts(zip: PizZip): string[] {
  return Object.keys(zip.files).filter(
    (name) =>
      !zip.files[name].dir &&
      (name === 'word/document.xml' ||
        /^word\/header\d+\.xml$/i.test(name) ||
        /^word\/footer\d+\.xml$/i.test(name))
  );
}

interface TextNodeMatch {
  fullMatchStart: number;
  fullMatchEnd: number;
  openTag: string;
  closeTag: string;
  rawInner: string;
  decoded: string;
}

/**
 * Extracts all <w:t> nodes inside a single <w:p> paragraph XML snippet.
 */
function findTextNodesInParagraph(paragraphXml: string): TextNodeMatch[] {
  const regex = /(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)/g;
  const nodes: TextNodeMatch[] = [];
  let m: RegExpExecArray | null;
  while ((m = regex.exec(paragraphXml)) !== null) {
    nodes.push({
      fullMatchStart: m.index,
      fullMatchEnd: m.index + m[0].length,
      openTag: m[1],
      closeTag: m[3],
      rawInner: m[2],
      decoded: decodeXmlEntities(m[2]),
    });
  }
  return nodes;
}

function getParagraphPlainText(paragraphXml: string): string {
  const nodes = findTextNodesInParagraph(paragraphXml);
  return nodes.map((n) => n.decoded).join('');
}

function ensurePreserveSpace(openTag: string): string {
  if (/xml:space\s*=/.test(openTag)) return openTag;
  return openTag.replace('<w:t', '<w:t xml:space="preserve"');
}

/**
 * Replaces every occurrence of literal `searchText` with `replacementText` inside a paragraph XML,
 * EVEN WHEN Word split `searchText` across multiple `<w:r><w:t>` runs!
 * Preserves the exact `<w:rPr>` formatting of the first run of each matched span
 * and keeps all surrounding runs, tables, styles, logos, and margins intact.
 */
function replaceInParagraphAcrossRuns(
  paragraphXml: string,
  searchText: string,
  replacementText: string
): string {
  if (!searchText) return paragraphXml;

  let currentXml = paragraphXml;
  let guard = 0;

  while (guard < 50) {
    guard++;
    const nodes = findTextNodesInParagraph(currentXml);
    if (nodes.length === 0) break;

    const joined = nodes.map((n) => n.decoded).join('');
    const idx = joined.indexOf(searchText);
    if (idx === -1) break;

    const matchStart = idx;
    const matchEnd = idx + searchText.length;

    // Map character offsets to node slices
    let cursor = 0;
    const newDecoded = nodes.map((n) => n.decoded);
    let inserted = false;

    for (let i = 0; i < nodes.length; i++) {
      const nodeLen = nodes[i].decoded.length;
      const nodeStart = cursor;
      const nodeEnd = cursor + nodeLen;
      cursor = nodeEnd;

      if (nodeEnd <= matchStart || nodeStart >= matchEnd) {
        continue;
      }

      const localStart = Math.max(0, matchStart - nodeStart);
      const localEnd = Math.min(nodeLen, matchEnd - nodeStart);
      const before = nodes[i].decoded.slice(0, localStart);
      const after = nodes[i].decoded.slice(localEnd);

      if (!inserted) {
        newDecoded[i] = before + replacementText + after;
        inserted = true;
      } else {
        newDecoded[i] = before + after;
      }
    }

    // Reconstruct paragraph XML from right to left to keep indices valid
    let rebuilt = currentXml;
    for (let i = nodes.length - 1; i >= 0; i--) {
      if (newDecoded[i] !== nodes[i].decoded) {
        const openTag = ensurePreserveSpace(nodes[i].openTag);
        const encoded = encodeXmlEntities(newDecoded[i]);
        rebuilt =
          rebuilt.slice(0, nodes[i].fullMatchStart) +
          openTag +
          encoded +
          nodes[i].closeTag +
          rebuilt.slice(nodes[i].fullMatchEnd);
      }
    }

    if (rebuilt === currentXml) break;
    currentXml = rebuilt;
  }

  return currentXml;
}

/**
 * Applies custom literal-text-to-canonical-marker mappings across all paragraphs
 * of document.xml, header*.xml, and footer*.xml.
 * Handles split Word runs cleanly without altering any institutional design.
 */
export function applyTextMappingToZip(
  zip: PizZip,
  textMapping: Partial<Record<CanonicalField, string>>
): void {
  const entries = CANONICAL_FIELDS.map((field) => ({
    field,
    search: (textMapping[field] ?? '').trim(),
    marker: CANONICAL_MARKERS[field],
  }))
    .filter((e) => e.search.length > 0 && e.search !== e.marker)
    // Longest search string first to prevent partial prefix collisions
    .sort((a, b) => b.search.length - a.search.length);

  if (entries.length === 0) return;

  const xmlParts = getRelevantXmlParts(zip);
  const paragraphRegex = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;

  for (const partName of xmlParts) {
    const file = zip.file(partName);
    if (!file) continue;
    const originalXml = file.asText();

    const updatedXml = originalXml.replace(paragraphRegex, (pXml) => {
      let modified = pXml;
      for (const entry of entries) {
        modified = replaceInParagraphAcrossRuns(modified, entry.search, entry.marker);
      }
      return modified;
    });

    if (updatedXml !== originalXml) {
      zip.file(partName, updatedXml);
    }
  }
}

/**
 * Expands standalone `{{RESPUESTA}}` paragraphs into multiple real `<w:p>` Word paragraphs
 * when the verbatim response text contains newlines (`\n`), cloning the exact `<w:pPr>`
 * and `<w:rPr>` formatting of the template paragraph.
 * This ensures multi-paragraph responses never stretch justified lines, overlap, or get clipped.
 */
function expandMultilineResponseParagraphs(
  zip: PizZip,
  normalizedRespuesta: string
): Record<string, string> {
  const extraData: Record<string, string> = {};
  if (!normalizedRespuesta.includes('\n')) {
    return extraData;
  }

  const lines = normalizedRespuesta.split('\n');
  const xmlParts = getRelevantXmlParts(zip);
  const paragraphRegex = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
  let blockIndex = 0;

  for (const partName of xmlParts) {
    const file = zip.file(partName);
    if (!file) continue;
    const originalXml = file.asText();

    const updatedXml = originalXml.replace(paragraphRegex, (pXml) => {
      const plain = getParagraphPlainText(pXml).trim();
      if (plain !== CANONICAL_MARKERS.RESPUESTA) {
        return pXml;
      }

      // Stitch the marker into a single clean run inside this paragraph first
      const stitched = replaceInParagraphAcrossRuns(
        pXml,
        CANONICAL_MARKERS.RESPUESTA,
        CANONICAL_MARKERS.RESPUESTA
      );

      // Extract paragraph opening tag and <w:pPr>
      const pOpenMatch = stitched.match(/^<w:p(?:\s[^>]*)?>/);
      const pOpen = pOpenMatch ? pOpenMatch[0] : '<w:p>';
      const pPrMatch = stitched.match(/<w:pPr>[\s\S]*?<\/w:pPr>/);
      const pPr = pPrMatch ? pPrMatch[0] : '';

      // Extract the <w:rPr> from the run containing {{RESPUESTA}}
      const runRegex = /<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g;
      let rPr = '';
      let rMatch: RegExpExecArray | null;
      while ((rMatch = runRegex.exec(stitched)) !== null) {
        if (rMatch[0].includes(CANONICAL_MARKERS.RESPUESTA)) {
          const rPrMatch = rMatch[0].match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
          if (rPrMatch) rPr = rPrMatch[0];
          break;
        }
      }

      const currentBlock = blockIndex++;
      const clonedParagraphs = lines.map((lineText, lineIdx) => {
        const key = `__RESP_${currentBlock}_${lineIdx}__`;
        extraData[key] = lineText;
        if (lineText.length === 0) {
          // Blank line paragraph preserving original paragraph style/spacing
          return `${pOpen}${pPr}<w:r>${rPr}<w:t xml:space="preserve"></w:t></w:r></w:p>`;
        }
        return `${pOpen}${pPr}<w:r>${rPr}<w:t xml:space="preserve">{{${key}}}</w:t></w:r></w:p>`;
      });

      return clonedParagraphs.join('');
    });

    if (updatedXml !== originalXml) {
      zip.file(partName, updatedXml);
    }
  }

  return extraData;
}

/**
 * Validates that an uploaded buffer is a genuine DOCX package.
 */
export function validateDocxBuffer(buffer: Buffer): { valid: boolean; error?: string } {
  if (!buffer || buffer.length < 4) {
    return { valid: false, error: 'El archivo está vacío o dañado.' };
  }
  // ZIP signature PK\x03\x04
  if (buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
    return { valid: false, error: 'El archivo no tiene un formato .docx (ZIP/OpenXML) válido.' };
  }
  try {
    const zip = new PizZip(buffer);
    if (!zip.file('word/document.xml')) {
      return {
        valid: false,
        error: 'El archivo .docx no contiene word/document.xml válido.',
      };
    }
    return { valid: true };
  } catch {
    return { valid: false, error: 'No se pudo leer la estructura interna del archivo .docx.' };
  }
}

/**
 * Inspects a DOCX template across document body, headers, and footers (run-aware),
 * detecting canonical markers and extracting unique paragraphs for optional manual mapping.
 */
export function analyzeDocxTemplate(
  buffer: Buffer,
  type: ClientType,
  fileName: string,
  textMapping: Partial<Record<CanonicalField, string>> = {}
): TemplateInfo {
  const zip = new PizZip(buffer);
  applyTextMappingToZip(zip, textMapping);

  const xmlParts = getRelevantXmlParts(zip);
  const paragraphRegex = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;

  const counts: Record<CanonicalField, number> = {
    NUMERO_EXPEDIENTE: 0,
    NOMBRE_CLIENTE: 0,
    SUBTITULO: 0,
    RESPUESTA: 0,
  };

  const extractedSet = new Set<string>();
  const extractedParagraphs: string[] = [];

  for (const partName of xmlParts) {
    const file = zip.file(partName);
    if (!file) continue;
    const xml = file.asText();
    let m: RegExpExecArray | null;
    while ((m = paragraphRegex.exec(xml)) !== null) {
      const plain = getParagraphPlainText(m[0]);
      const trimmed = plain.trim();
      if (trimmed.length > 0 && !extractedSet.has(trimmed) && extractedParagraphs.length < 80) {
        extractedSet.add(trimmed);
        extractedParagraphs.push(trimmed);
      }

      for (const field of CANONICAL_FIELDS) {
        const marker = CANONICAL_MARKERS[field];
        let pos = 0;
        while ((pos = plain.indexOf(marker, pos)) !== -1) {
          counts[field]++;
          pos += marker.length;
        }
      }
    }
  }

  const markers: TemplateFieldDetection[] = CANONICAL_FIELDS.map((field) => ({
    field,
    marker: CANONICAL_MARKERS[field],
    found: counts[field] > 0,
    occurrences: counts[field],
    mappedSourceText: textMapping[field] || undefined,
  }));

  return {
    type,
    fileName,
    fileSize: buffer.length,
    uploadedAt: new Date().toISOString(),
    markers,
    allMarkersReady: markers.every((mk) => mk.found),
    textMapping,
    extractedParagraphs,
    xmlPartsScanned: xmlParts.length,
  };
}

/**
 * Deterministically renders a personalized DOCX buffer from an original template buffer.
 * Preserves 100% of original design (colors, headers, footers, logos, margins, fonts, tables, signatures).
 * Uses verbatim text with zero AI alteration.
 */
export function renderPersonalizedDocx(
  templateBuffer: Buffer,
  data: LetterSubstitutionData,
  textMapping: Partial<Record<CanonicalField, string>> = {}
): Buffer {
  const zip = new PizZip(templateBuffer);

  // 1. Apply any custom text-to-marker mappings across split runs
  applyTextMappingToZip(zip, textMapping);

  // Normalize CRLF/CR to LF while preserving every character and blank paragraph verbatim
  const normalizedRespuesta = data.RESPUESTA.replace(/\r\n/g, '\n').replace(/\r/g, '\n');

  // 2. Expand standalone {{RESPUESTA}} paragraphs into real Word paragraphs preserving styles
  const multilineExtraData = expandMultilineResponseParagraphs(zip, normalizedRespuesta);

  // 3. Run Docxtemplater deterministically with {{ }} delimiters (handles split runs across entire doc)
  const doc = new Docxtemplater(zip, {
    delimiters: { start: '{{', end: '}}' },
    paragraphLoop: true,
    linebreaks: true,
    nullGetter: () => '',
  });

  doc.render({
    NUMERO_EXPEDIENTE: data.NUMERO_EXPEDIENTE,
    NOMBRE_CLIENTE: data.NOMBRE_CLIENTE,
    SUBTITULO: data.SUBTITULO,
    RESPUESTA: normalizedRespuesta,
    ...multilineExtraData,
  });

  return doc.getZip().generate({
    type: 'nodebuffer',
    compression: 'DEFLATE',
  }) as Buffer;
}

/**
 * Extracts all plain text from a DOCX buffer (body + headers + footers) for automated verification tests.
 */
export function extractAllTextFromDocx(buffer: Buffer): string {
  const zip = new PizZip(buffer);
  const xmlParts = getRelevantXmlParts(zip);
  const paragraphRegex = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
  const paragraphs: string[] = [];

  for (const partName of xmlParts) {
    const file = zip.file(partName);
    if (!file) continue;
    const xml = file.asText();
    let m: RegExpExecArray | null;
    while ((m = paragraphRegex.exec(xml)) !== null) {
      paragraphs.push(getParagraphPlainText(m[0]));
    }
  }
  return paragraphs.join('\n');
}
