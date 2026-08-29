import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { writeFileSync, readFileSync, existsSync, createWriteStream } from "fs";
import { readFile } from "fs/promises";
import { resolve, join, dirname } from "path";
import { fileURLToPath } from "url";

// Absolute path to this file's directory, regardless of the caller's cwd.
const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);
const SCRIPTS_DIR = join(__dirname, "scripts");

// Python 3 interpreter: override with the TAWAZ_PYTHON env var if "python3"
// isn't on PATH (e.g. some Termux/Windows setups).
const PYTHON_BIN = process.env.TAWAZ_PYTHON || "python3";

// Runs one of the bundled Python helper scripts safely: execFileSync with
// an argv array never goes through a shell, so arguments (paths, JSON
// blobs, user text) can contain quotes, spaces, $(), backticks, etc.
// without any manual escaping or injection risk.
async function runPythonScript(scriptName, args, timeoutMs = 15000) {
  const { execFileSync } = await import("child_process");
  const scriptPath = join(SCRIPTS_DIR, scriptName);
  return execFileSync(PYTHON_BIN, [scriptPath, ...args], {
    encoding: "utf-8",
    timeout: timeoutMs,
  });
}

// Office library imports
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  ImageRun,
} from "docx";

import PptxGenJS from "pptxgenjs";

import ExcelJS from "exceljs";

import JSZip from "jszip";

import PDFDocument from "pdfkit";

// ---- Raw-XML helpers for editing an existing DOCX in place ----
// The `docx` npm package can only WRITE documents (there is no
// Document.load API), so real editing of an existing .docx has to
// happen at the OOXML level: a .docx is a zip archive, and its text
// lives in word/document.xml.

function xmlEscape(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// ---- Minimal image dimension readers (no extra dependency) ----
// Only PNG and baseline/progressive JPEG are supported, since those are
// what create_diagram/create_chart actually produce. Falls back to a
// reasonable default if the format isn't recognized.

function getPngDimensions(buffer) {
  // PNG signature (8 bytes) + IHDR chunk: length(4) type(4) width(4) height(4)
  if (buffer.length < 24 || buffer.readUInt32BE(0) !== 0x89504e47) return null;
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
}

function getJpegDimensions(buffer) {
  if (buffer.length < 4 || buffer[0] !== 0xff || buffer[1] !== 0xd8) return null;
  let offset = 2;
  while (offset < buffer.length) {
    if (buffer[offset] !== 0xff) break;
    const marker = buffer[offset + 1];
    // SOF0..SOF15 markers (excluding DHT/JPG/DAC) carry the dimensions.
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      return { height: buffer.readUInt16BE(offset + 5), width: buffer.readUInt16BE(offset + 7) };
    }
    const segmentLength = buffer.readUInt16BE(offset + 2);
    offset += 2 + segmentLength;
  }
  return null;
}

function getImageDimensions(buffer, filePath) {
  const ext = (filePath.split(".").pop() || "").toLowerCase();
  let dims = null;
  if (ext === "png") dims = getPngDimensions(buffer);
  else if (ext === "jpg" || ext === "jpeg") dims = getJpegDimensions(buffer);
  return dims || { width: 800, height: 500 }; // reasonable fallback
}

// Scales pixel dimensions down (never up) to fit within maxWidthPx,
// preserving aspect ratio.
function scaleToMaxWidth(dims, maxWidthPx) {
  if (dims.width <= maxWidthPx) return dims;
  const ratio = maxWidthPx / dims.width;
  return { width: maxWidthPx, height: Math.round(dims.height * ratio) };
}

// Builds a raw <w:p>...</w:p> OOXML string for one content block.
function blockToXml(block) {
  const text = xmlEscape(block.text || "");
  switch (block.type) {
    case "heading": {
      const level = block.level === 1 || block.level === 2 || block.level === 3 ? block.level : 1;
      return `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
    }
    case "bullet": {
      // No numbering.xml entry is guaranteed to exist, so bullets are
      // rendered as a literal "• " prefix rather than true list numbering
      // — this keeps the file valid without needing to touch numbering.xml.
      const indent = "    ".repeat(block.level || 0);
      return `<w:p><w:r><w:t xml:space="preserve">${indent}\u2022 ${text}</w:t></w:r></w:p>`;
    }
    case "table": {
      if (!block.rows || block.rows.length === 0) return "";
      const rowsXml = block.rows
        .map((row, rowIdx) => {
          const cellsXml = row
            .map((cell) => {
              const cellText = xmlEscape(cell);
              const runProps = rowIdx === 0 ? "<w:rPr><w:b/></w:rPr>" : "";
              return `<w:tc><w:p><w:r>${runProps}<w:t xml:space="preserve">${cellText}</w:t></w:r></w:p></w:tc>`;
            })
            .join("");
          return `<w:tr>${cellsXml}</w:tr>`;
        })
        .join("");
      return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr>${rowsXml}</w:tbl><w:p/>`;
    }
    case "paragraph":
    default: {
      const runProps = [];
      if (block.bold) runProps.push("<w:b/>");
      if (block.italic) runProps.push("<w:i/>");
      if (block.color) runProps.push(`<w:color w:val="${xmlEscape(block.color)}"/>`);
      if (block.size) runProps.push(`<w:sz w:val="${block.size}"/>`);
      const rPr = runProps.length ? `<w:rPr>${runProps.join("")}</w:rPr>` : "";
      return `<w:p><w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
    }
  }
}

function blocksToXml(content) {
  return (content || []).map(blockToXml).join("");
}

// Embeds an image into an existing DOCX zip (adds the media file, wires
// up the relationship, and ensures the DrawingML namespaces the <w:drawing>
// markup needs are declared on the document root) and returns the
// <w:p>...</w:p> XML for a paragraph containing that image.
// Returns { paragraphXml, updatedDocumentXml } — the caller must use the
// returned updatedDocumentXml as the new value of the in-memory document
// XML, since the root tag's namespace declarations may have changed.
async function embedImageIntoDocxZip(zip, documentXml, imagePath, maxWidthInches) {
  const imgBuffer = readFileSync(imagePath);
  const rawDims = getImageDimensions(imgBuffer, imagePath);
  const maxWidthPx = (maxWidthInches || 6) * 96;
  const dims = scaleToMaxWidth(rawDims, maxWidthPx);
  const cx = Math.round(dims.width * 9525); // px -> EMU at 96dpi
  const cy = Math.round(dims.height * 9525);

  const ext = (imagePath.split(".").pop() || "png").toLowerCase();
  let maxImageNum = 0;
  zip.forEach((relativePath) => {
    const m = relativePath.match(/^word\/media\/image(\d+)\./);
    if (m) maxImageNum = Math.max(maxImageNum, parseInt(m[1], 10));
  });
  const imageNum = maxImageNum + 1;
  const mediaPath = `word/media/image${imageNum}.${ext}`;
  zip.file(mediaPath, imgBuffer);

  let relsXml = await zip.file("word/_rels/document.xml.rels").async("string");
  let maxRelId = 0;
  const relIdRe = /Id="rId(\d+)"/g;
  let relMatch;
  while ((relMatch = relIdRe.exec(relsXml)) !== null) maxRelId = Math.max(maxRelId, parseInt(relMatch[1], 10));
  const newRelId = "rId" + (maxRelId + 1);
  const newRel = `<Relationship Id="${newRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${imageNum}.${ext}"/>`;
  relsXml = relsXml.replace("</Relationships>", newRel + "</Relationships>");
  zip.file("word/_rels/document.xml.rels", relsXml);

  // The <w:drawing> markup needs xmlns:a (DrawingML) and xmlns:pic
  // (picture), which docx-package-generated documents don't declare by
  // default. Add them to the root <w:document> tag if missing.
  let updatedDocumentXml = documentXml;
  const rootTagMatch = updatedDocumentXml.match(/^<\?xml[^>]*\?>\s*<w:document\b[^>]*>/);
  if (rootTagMatch && !rootTagMatch[0].includes("xmlns:a=")) {
    updatedDocumentXml = updatedDocumentXml.replace(
      "<w:document ",
      '<w:document xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
    );
  }

  const shapeName = `Picture ${imageNum}`;
  const paragraphXml = `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${imageNum}" name="${xmlEscape(shapeName)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${imageNum}" name="${xmlEscape(shapeName)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${newRelId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  return { paragraphXml, updatedDocumentXml };
}

// Async version of blocksToXml that also handles "image" blocks by
// embedding them into the zip as it builds the XML.
async function blocksToXmlAsync(zip, documentXmlRef, content) {
  let xmlParts = "";
  let currentDocXml = documentXmlRef.value;
  for (const block of content || []) {
    if (block.type === "image" && block.path && existsSync(block.path)) {
      const { paragraphXml, updatedDocumentXml } = await embedImageIntoDocxZip(
        zip,
        currentDocXml,
        block.path,
        block.maxWidthInches
      );
      xmlParts += paragraphXml;
      currentDocXml = updatedDocumentXml;
    } else {
      xmlParts += blockToXml(block);
    }
  }
  documentXmlRef.value = currentDocXml;
  return xmlParts;
}

// ---- Reading an existing DOCX back into structured content blocks ----

function decodeXmlEntities(str) {
  return str
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function extractRunText(fragment) {
  let text = "";
  // <w:t(?:\s[^>]*)?> deliberately does NOT match <w:tc> / <w:tbl> — a
  // naive `<w:t[^>]*>` also matches those since "c"/"bl" satisfy [^>]*,
  // silently swallowing table-cell markup as if it were run text.
  const runRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br\/>/g;
  let m;
  while ((m = runRe.exec(fragment)) !== null) {
    if (m[0] === "<w:tab/>") text += "\t";
    else if (m[0] === "<w:br/>") text += "\n";
    else text += decodeXmlEntities(m[1] || "");
  }
  return text;
}

function paragraphToBlock(pXml) {
  const styleMatch = pXml.match(/<w:pStyle w:val="([^"]+)"/);
  const style = styleMatch ? styleMatch[1] : null;
  const text = extractRunText(pXml);
  const hasNumPr = /<w:numPr>/.test(pXml);

  if (style === "Title") return { type: "heading", level: 1, text };
  if (style === "Heading1") return { type: "heading", level: 1, text };
  if (style === "Heading2") return { type: "heading", level: 2, text };
  if (style === "Heading3") return { type: "heading", level: 3, text };
  if (style === "ListParagraph" || hasNumPr) return { type: "bullet", text };
  return { type: "paragraph", text };
}

function tableToBlock(tblXml) {
  const rowRe = /<w:tr\b[\s\S]*?<\/w:tr>/g;
  const cellRe = /<w:tc\b[\s\S]*?<\/w:tc>/g;
  const rows = [];
  let rowMatch;
  while ((rowMatch = rowRe.exec(tblXml)) !== null) {
    const row = [];
    let cellMatch;
    cellRe.lastIndex = 0;
    while ((cellMatch = cellRe.exec(rowMatch[0])) !== null) {
      row.push(extractRunText(cellMatch[0]));
    }
    rows.push(row);
  }
  return { type: "table", rows };
}

// Parses word/document.xml into the same content-block schema that
// create_docx/edit_docx accept, so a document can be read, inspected,
// and fed straight back into an edit operation.
function parseDocxBodyToBlocks(xml) {
  const bodyMatch = xml.match(/<w:body>([\s\S]*)<\/w:body>/);
  const body = bodyMatch ? bodyMatch[1] : xml;
  const blocks = [];
  const topLevelRe = /<w:tbl\b[\s\S]*?<\/w:tbl>|<w:p\/>|<w:p\b[\s\S]*?<\/w:p>/g;
  let m;
  while ((m = topLevelRe.exec(body)) !== null) {
    const chunk = m[0];
    if (chunk.startsWith("<w:tbl")) {
      blocks.push(tableToBlock(chunk));
    } else if (chunk === "<w:p/>") {
      // empty spacer paragraph — skip, it carries no content
      continue;
    } else {
      const block = paragraphToBlock(chunk);
      if (block.text.trim() !== "" || block.type !== "paragraph") blocks.push(block);
    }
  }
  return blocks;
}

// ---- Raw-XML helpers for reading and editing an existing PPTX in place ----
// pptxgenjs (used for create_pptx) is write-only, just like the `docx`
// package — so real reading/editing of an existing .pptx also has to
// happen at the OOXML level.

function extractPptxParagraphs(slideXml) {
  const paraRe = /<a:p\b[\s\S]*?<\/a:p>/g;
  const textRe = /<a:t>([\s\S]*?)<\/a:t>/g;
  const paragraphs = [];
  let pMatch;
  while ((pMatch = paraRe.exec(slideXml)) !== null) {
    let text = "";
    let tMatch;
    textRe.lastIndex = 0;
    while ((tMatch = textRe.exec(pMatch[0])) !== null) {
      text += decodeXmlEntities(tMatch[1]);
    }
    if (text !== "") paragraphs.push(text);
  }
  return paragraphs;
}

function parseSlideIdList(presentationXml) {
  const listMatch = presentationXml.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/);
  if (!listMatch) return [];
  const idRe = /<p:sldId id="(\d+)" r:id="(rId\d+)"\/>/g;
  const entries = [];
  let m;
  while ((m = idRe.exec(listMatch[1])) !== null) {
    entries.push({ id: m[1], rId: m[2] });
  }
  return entries;
}

function parseRelsMap(relsXml) {
  const relRe = /<Relationship Id="(rId\d+)"[^>]*Target="([^"]+)"/g;
  const map = {};
  let m;
  while ((m = relRe.exec(relsXml)) !== null) {
    map[m[1]] = m[2];
  }
  return map;
}

// Returns ordered slide info: [{ order, rId, file }], matching the
// actual slide order shown in PowerPoint (from <p:sldIdLst>), not
// however slideN.xml files happen to be numbered on disk.
async function getOrderedPptxSlides(zip) {
  const presentationXml = await zip.file("ppt/presentation.xml").async("string");
  const relsXml = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
  const relsMap = parseRelsMap(relsXml);
  const idList = parseSlideIdList(presentationXml);
  return idList.map((entry, order) => ({
    order,
    id: entry.id,
    rId: entry.rId,
    file: "ppt/" + relsMap[entry.rId],
  }));
}

async function readPptxStructured(zip) {
  const slides = await getOrderedPptxSlides(zip);
  const result = [];
  for (const slide of slides) {
    const slideFile = zip.file(slide.file);
    if (!slideFile) continue;
    const xml = await slideFile.async("string");
    const paragraphs = extractPptxParagraphs(xml);
    result.push({
      index: slide.order,
      title: paragraphs[0] || "",
      textLines: paragraphs.slice(1),
    });
  }
  return result;
}

// Builds a minimal but valid <p:sld> XML document for a new slide: a
// title shape plus one shape per content block. Tables are rendered as
// pipe-delimited text lines rather than a true <a:tbl> graphicFrame —
// a deliberate scope trade-off to keep raw-slide generation reliable.
// Builds a minimal but valid <p:sld> XML document for a new slide: a
// title shape plus one shape per content block. Tables are rendered as
// pipe-delimited text lines rather than a true <a:tbl> graphicFrame —
// a deliberate scope trade-off to keep raw-slide generation reliable.
// Also embeds any "image" blocks as real <p:pic> shapes; since each
// slide's relationship IDs are local to its own _rels file, this
// returns the extra <Relationship> entries the caller must merge into
// that file alongside the (already-present) slideLayout relationship.
async function buildPptxSlideXml(zip, title, contentBlocks) {
  let shapeId = 1;
  let localRelId = 2; // rId1 is reserved for the slideLayout relationship
  const shapes = [];
  const imageRels = [];

  function textShape(text, { y, size, bold, color }) {
    shapeId++;
    return `<p:sp><p:nvSpPr><p:cNvPr id="${shapeId}" name="Text ${shapeId}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="8229600" cy="731520"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/><a:p><a:pPr indent="0" marL="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="${bold ? 1 : 0}" dirty="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:rPr><a:t>${xmlEscape(text)}</a:t></a:r></a:p></p:txBody></p:sp>`;
  }

  async function imageShape(imagePath, y, widthInches) {
    const imgBuffer = readFileSync(imagePath);
    const rawDims = getImageDimensions(imgBuffer, imagePath);
    const w = widthInches || 5;
    const h = (rawDims.height / rawDims.width) * w;
    const cx = Math.round(w * 914400);
    const cy = Math.round(h * 914400);

    let maxImageNum = 0;
    zip.forEach((relativePath) => {
      const m = relativePath.match(/^ppt\/media\/image(\d+)\./);
      if (m) maxImageNum = Math.max(maxImageNum, parseInt(m[1], 10));
    });
    const imageNum = maxImageNum + 1;
    const ext = (imagePath.split(".").pop() || "png").toLowerCase();
    zip.file(`ppt/media/image${imageNum}.${ext}`, imgBuffer);

    const rId = "rId" + localRelId++;
    imageRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${imageNum}.${ext}"/>`);

    shapeId++;
    return {
      xml: `<p:pic><p:nvPicPr><p:cNvPr id="${shapeId}" name="Picture ${shapeId}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="457200" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
      heightEmu: cy,
    };
  }

  let y = 1188720; // ~1.3in, matches create_pptx's body content start
  shapes.push(textShape(title || "", { y: 274320, size: 2400, bold: true, color: "0066CC" }));

  for (const block of contentBlocks || []) {
    if (block.type === "table" && block.rows) {
      const asText = block.rows.map((r) => r.join(" | ")).join("\n");
      shapes.push(textShape(asText, { y, size: 1400, bold: false, color: "000000" }));
      y += 731520;
    } else if (block.type === "bullet" && block.items) {
      const asText = block.items.map((i) => "\u2022 " + i).join("\n");
      shapes.push(textShape(asText, { y, size: 1400, bold: false, color: "000000" }));
      y += 731520;
    } else if (block.type === "image" && block.path && existsSync(block.path)) {
      const { xml: picXml, heightEmu } = await imageShape(block.path, y, block.widthInches);
      shapes.push(picXml);
      y += heightEmu + 137160; // + ~0.15in gap
    } else {
      shapes.push(textShape(block.text || "", { y, size: 1600, bold: false, color: "000000" }));
      y += 731520;
    }
  }

  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  return { xml, imageRels };
}

function nextPptxSlideNumber(zip) {
  let max = 0;
  zip.forEach((relativePath) => {
    const m = relativePath.match(/^ppt\/slides\/slide(\d+)\.xml$/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return max + 1;
}

function nextPptxRelId(relsXml) {
  let max = 0;
  const re = /Id="rId(\d+)"/g;
  let m;
  while ((m = re.exec(relsXml)) !== null) max = Math.max(max, parseInt(m[1], 10));
  return "rId" + (max + 1);
}

// Adds a brand-new slide part into the zip and wires it up in
// presentation.xml / its rels / [Content_Types].xml, WITHOUT touching
// any existing slide's XML — so existing content and formatting is
// never rebuilt or lost.
async function addSlideToPptxZip(zip, title, contentBlocks, position) {
  const slideNum = nextPptxSlideNumber(zip);
  const slidePath = `ppt/slides/slide${slideNum}.xml`;
  const slideRelsPath = `ppt/slides/_rels/slide${slideNum}.xml.rels`;

  const { xml: slideXml, imageRels } = await buildPptxSlideXml(zip, title, contentBlocks);
  zip.file(slidePath, slideXml);
  zip.file(
    slideRelsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>${imageRels.join("")}</Relationships>`
  );

  // Register the new part's content type.
  let contentTypesXml = await zip.file("[Content_Types].xml").async("string");
  const override = `<Override PartName="/${slidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
  contentTypesXml = contentTypesXml.replace("</Types>", override + "</Types>");
  zip.file("[Content_Types].xml", contentTypesXml);

  // Register the relationship from presentation.xml to the new slide.
  let relsXml = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
  const newRelId = nextPptxRelId(relsXml);
  const newRel = `<Relationship Id="${newRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNum}.xml"/>`;
  relsXml = relsXml.replace("</Relationships>", newRel + "</Relationships>");
  zip.file("ppt/_rels/presentation.xml.rels", relsXml);

  // Insert into <p:sldIdLst> at the requested position (default: end).
  let presentationXml = await zip.file("ppt/presentation.xml").async("string");
  const existingIds = parseSlideIdList(presentationXml).map((e) => parseInt(e.id, 10));
  const newSlideId = (existingIds.length ? Math.max(...existingIds) : 255) + 1;
  const newEntry = `<p:sldId id="${newSlideId}" r:id="${newRelId}"/>`;

  const listMatch = presentationXml.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/);
  const currentEntries = listMatch ? listMatch[1] : "";
  const entryRe = /<p:sldId id="\d+" r:id="rId\d+"\/>/g;
  const entries = currentEntries.match(entryRe) || [];
  const insertAt = typeof position === "number" ? Math.max(0, Math.min(position, entries.length)) : entries.length;
  entries.splice(insertAt, 0, newEntry);
  presentationXml = presentationXml.replace(
    /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
    `<p:sldIdLst>${entries.join("")}</p:sldIdLst>`
  );
  zip.file("ppt/presentation.xml", presentationXml);
}

async function deleteSlideFromPptxZip(zip, slideIndex) {
  const slides = await getOrderedPptxSlides(zip);
  const target = slides[slideIndex];
  if (!target) throw new Error(`Slide index ${slideIndex} out of range (deck has ${slides.length} slides)`);

  let presentationXml = await zip.file("ppt/presentation.xml").async("string");
  presentationXml = presentationXml.replace(
    `<p:sldId id="${target.id}" r:id="${target.rId}"/>`,
    ""
  );
  zip.file("ppt/presentation.xml", presentationXml);

  let relsXml = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
  relsXml = relsXml.replace(
    new RegExp(`<Relationship Id="${target.rId}"[^>]*/>`),
    ""
  );
  zip.file("ppt/_rels/presentation.xml.rels", relsXml);

  let contentTypesXml = await zip.file("[Content_Types].xml").async("string");
  contentTypesXml = contentTypesXml.replace(
    `<Override PartName="/${target.file}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    ""
  );
  zip.file("[Content_Types].xml", contentTypesXml);

  zip.remove(target.file);
  zip.remove(target.file.replace(/slides\/([^/]+)\.xml$/, "slides/_rels/$1.xml.rels"));
}

async function updateSlideInPptxZip(zip, slideIndex, title, contentBlocks) {
  const slides = await getOrderedPptxSlides(zip);
  const target = slides[slideIndex];
  if (!target) throw new Error(`Slide index ${slideIndex} out of range (deck has ${slides.length} slides)`);
  const { xml: slideXml, imageRels } = await buildPptxSlideXml(zip, title, contentBlocks);
  zip.file(target.file, slideXml);
  // Regenerate this slide's own rels file too, since we're fully
  // replacing its content (any images it used before are now orphaned
  // shape references, so the rels must match the new shape set).
  const slideRelsPath = target.file.replace(/slides\/([^/]+)\.xml$/, "slides/_rels/$1.xml.rels");
  zip.file(
    slideRelsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>${imageRels.join("")}</Relationships>`
  );
}

// Create MCP server
const server = new McpServer({
  name: "tawaz-mcp",
  version: "1.0.0",
});

// ==================== DOCX TOOLS ====================

server.tool(
  "create_docx",
  "Create a Word document (DOCX) with content",
  {
    outputPath: z.string().describe("Output file path for the DOCX file"),
    title: z.string().optional().describe("Document title"),
    content: z
      .array(
        z.object({
          type: z.enum(["heading", "paragraph", "bullet", "table", "image"]).describe("Content block type"),
          text: z.string().optional().describe("Text content"),
          level: z.number().optional().describe("Heading level (1-3) or bullet indent level"),
          bold: z.boolean().optional().describe("Bold formatting"),
          italic: z.boolean().optional().describe("Italic formatting"),
          color: z.string().optional().describe("Text color (hex without #)"),
          size: z.number().optional().describe("Font size in half-points"),
          rows: z
            .array(z.array(z.string()))
            .optional()
            .describe("Table rows as array of arrays (first row = header)"),
          path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file (e.g. output from create_diagram/create_chart)"),
          maxWidthInches: z.number().optional().describe("For type 'image': max display width in inches, aspect-ratio preserved (default: 6)"),
        })
      )
      .describe("Array of content blocks"),
  },
  async ({ outputPath, title, content }) => {
    try {
      const children = [];

      // Add title if provided
      if (title) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: title, bold: true, size: 48 })],
            heading: HeadingLevel.TITLE,
            alignment: AlignmentType.CENTER,
          })
        );
        children.push(new Paragraph({}));
      }

      // Process content blocks
      for (const block of content) {
        switch (block.type) {
          case "heading": {
            const headingLevel =
              block.level === 1
                ? HeadingLevel.HEADING_1
                : block.level === 2
                  ? HeadingLevel.HEADING_2
                  : HeadingLevel.HEADING_3;
            children.push(
              new Paragraph({
                children: [new TextRun({ text: block.text || "", bold: true })],
                heading: headingLevel,
              })
            );
            break;
          }
          case "paragraph":
            children.push(
              new Paragraph({
                children: [
                  new TextRun({
                    text: block.text || "",
                    bold: block.bold,
                    italics: block.italic,
                    color: block.color,
                    size: block.size,
                  }),
                ],
              })
            );
            break;
          case "bullet":
            children.push(
              new Paragraph({
                children: [new TextRun({ text: block.text || "" })],
                bullet: { level: block.level || 0 },
              })
            );
            break;
          case "image": {
            if (block.path && existsSync(block.path)) {
              const imgBuffer = readFileSync(block.path);
              const rawDims = getImageDimensions(imgBuffer, block.path);
              const maxWidthPx = (block.maxWidthInches || 6) * 96; // 96px/inch, matches docx's pixel-based transformation
              const dims = scaleToMaxWidth(rawDims, maxWidthPx);
              const ext = (block.path.split(".").pop() || "png").toLowerCase();
              children.push(
                new Paragraph({
                  children: [
                    new ImageRun({
                      data: imgBuffer,
                      transformation: { width: dims.width, height: dims.height },
                      type: ext === "jpg" ? "jpeg" : ext,
                    }),
                  ],
                })
              );
            }
            break;
          }
          case "table": {
            if (block.rows && block.rows.length > 0) {
              const tableRows = block.rows.map(
                (row, rowIdx) =>
                  new TableRow({
                    children: row.map(
                      (cell) =>
                        new TableCell({
                          children: [
                            new Paragraph({
                              children: [
                                new TextRun({
                                  text: cell,
                                  bold: rowIdx === 0,
                                }),
                              ],
                            }),
                          ],
                        })
                    ),
                  })
              );
              children.push(
                new Table({
                  rows: tableRows,
                  width: { size: 100, type: WidthType.PERCENTAGE },
                })
              );
              children.push(new Paragraph({}));
            }
            break;
          }
        }
      }

      const doc = new Document({ sections: [{ children }] });
      const buffer = await Packer.toBuffer(doc);
      writeFileSync(outputPath, buffer);

      return {
        content: [
          {
            type: "text",
            text: `DOCX file created successfully: ${outputPath}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error creating DOCX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== PDF TOOLS ====================
// True DOCX/PPTX -> PDF conversion normally goes through headless
// LibreOffice, which isn't reliably available on Termux/Android — so
// this generates PDFs directly instead, using the same content-block
// schema as create_docx for consistency.

server.tool(
  "create_pdf",
  "Create a PDF document directly (headings, paragraphs, bullets, tables, images) — use this instead of create_docx when the deliverable needs to be a PDF",
  {
    outputPath: z.string().describe("Output file path for the PDF file"),
    title: z.string().optional().describe("Document title"),
    content: z
      .array(
        z.object({
          type: z.enum(["heading", "paragraph", "bullet", "table", "image"]).describe("Content block type"),
          text: z.string().optional().describe("Text content"),
          level: z.number().optional().describe("Heading level (1-3) or bullet indent level"),
          bold: z.boolean().optional().describe("Bold formatting"),
          italic: z.boolean().optional().describe("Italic formatting"),
          color: z.string().optional().describe("Text color as a hex string, e.g. '#0066CC'"),
          rows: z.array(z.array(z.string())).optional().describe("Table rows as array of arrays (first row = header)"),
          path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file"),
          maxWidthInches: z.number().optional().describe("For type 'image': max display width in inches (default: 6)"),
        })
      )
      .describe("Array of content blocks"),
  },
  async ({ outputPath, title, content }) => {
    try {
      const doc = new PDFDocument({ margin: 72 }); // 1 inch margins
      const stream = createWriteStream(outputPath);
      doc.pipe(stream);

      if (title) {
        doc.fontSize(24).font("Helvetica-Bold").text(title, { align: "center" });
        doc.moveDown(1.5);
      }

      const headingSizes = { 1: 20, 2: 16, 3: 13 };

      for (const block of content) {
        switch (block.type) {
          case "heading": {
            const level = block.level === 2 || block.level === 3 ? block.level : 1;
            doc.fontSize(headingSizes[level]).font("Helvetica-Bold").fillColor("#000000").text(block.text || "");
            doc.moveDown(0.5);
            break;
          }
          case "paragraph": {
            doc
              .fontSize(11)
              .font(block.bold ? (block.italic ? "Helvetica-BoldOblique" : "Helvetica-Bold") : block.italic ? "Helvetica-Oblique" : "Helvetica")
              .fillColor(block.color || "#000000")
              .text(block.text || "");
            doc.moveDown(0.5);
            break;
          }
          case "bullet": {
            const indent = (block.level || 0) * 20;
            doc.fontSize(11).font("Helvetica").fillColor("#000000").text(`\u2022 ${block.text || ""}`, { indent });
            doc.moveDown(0.2);
            break;
          }
          case "table": {
            if (block.rows && block.rows.length > 0) {
              const startX = doc.x;
              let y = doc.y;
              const colCount = block.rows[0].length;
              const tableWidth = doc.page.width - doc.page.margins.left - doc.page.margins.right;
              const colWidth = tableWidth / colCount;
              const rowHeight = 22;

              block.rows.forEach((row, rowIdx) => {
                if (y + rowHeight > doc.page.height - doc.page.margins.bottom) {
                  doc.addPage();
                  y = doc.y;
                }
                row.forEach((cell, colIdx) => {
                  const cellX = startX + colIdx * colWidth;
                  doc
                    .rect(cellX, y, colWidth, rowHeight)
                    .stroke("#CCCCCC");
                  doc
                    .fontSize(10)
                    .font(rowIdx === 0 ? "Helvetica-Bold" : "Helvetica")
                    .fillColor("#000000")
                    .text(cell, cellX + 4, y + 6, { width: colWidth - 8, height: rowHeight - 8, ellipsis: true });
                });
                y += rowHeight;
              });
              doc.y = y + 12;
              doc.x = startX;
            }
            break;
          }
          case "image": {
            if (block.path && existsSync(block.path)) {
              const imgBuffer = readFileSync(block.path);
              const rawDims = getImageDimensions(imgBuffer, block.path);
              const maxWidthPts = (block.maxWidthInches || 6) * 72;
              const dims = scaleToMaxWidth(rawDims, maxWidthPts);
              if (doc.y + dims.height > doc.page.height - doc.page.margins.bottom) {
                doc.addPage();
              }
              doc.image(imgBuffer, { width: dims.width, height: dims.height });
              doc.moveDown(0.5);
            }
            break;
          }
        }
      }

      doc.end();
      await new Promise((res, rej) => {
        stream.on("finish", res);
        stream.on("error", rej);
      });

      return {
        content: [{ type: "text", text: `PDF file created successfully: ${outputPath}` }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error creating PDF: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== PPTX TOOLS ====================

server.tool(
  "create_pptx",
  "Create a PowerPoint presentation (PPTX) with slides",
  {
    outputPath: z.string().describe("Output file path for the PPTX file"),
    title: z.string().optional().describe("Presentation title"),
    slides: z
      .array(
        z.object({
          title: z.string().describe("Slide title"),
          content: z
            .array(
              z.object({
                type: z.enum(["text", "bullet", "table", "image"]).describe("Content type"),
                text: z.string().optional().describe("Text content"),
                items: z.array(z.string()).optional().describe("Bullet items"),
                rows: z
                  .array(z.array(z.string()))
                  .optional()
                  .describe("Table rows"),
                path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file (e.g. output from create_diagram/create_chart)"),
                widthInches: z.number().optional().describe("For type 'image': display width in inches (default: 6, aspect ratio preserved)"),
              })
            )
            .describe("Slide content elements"),
          layout: z
            .enum(["title", "titleContent", "twoColumn"])
            .optional()
            .describe("Slide layout"),
        })
      )
      .describe("Array of slides"),
  },
  async ({ outputPath, title, slides }) => {
    try {
      const pptx = new PptxGenJS();

      // Set presentation metadata
      pptx.title = title || "Presentation";
      pptx.author = "Tawaz MCP";

      // Add title slide if provided
      if (title) {
        const titleSlide = pptx.addSlide();
        titleSlide.addText(title, {
          x: 1,
          y: 2.5,
          w: 8,
          h: 2,
          fontSize: 36,
          bold: true,
          align: "center",
        });
        titleSlide.addText("Created with Tawaz MCP", {
          x: 1,
          y: 4.5,
          w: 8,
          h: 1,
          fontSize: 14,
          color: "666666",
          align: "center",
        });
      }

      // Add content slides
      for (const slide of slides) {
        const pptxSlide = pptx.addSlide();

        // Add slide title
        pptxSlide.addText(slide.title, {
          x: 0.5,
          y: 0.3,
          w: 9,
          h: 0.8,
          fontSize: 24,
          bold: true,
          color: "0066CC",
        });

        let yPos = 1.3;

        for (const element of (slide.content || [])) {
          switch (element.type) {
            case "text":
              pptxSlide.addText(element.text || "", {
                x: 0.5,
                y: yPos,
                w: 9,
                h: 0.5,
                fontSize: 16,
              });
              yPos += 0.6;
              break;

            case "bullet":
              if (element.items) {
                const bulletText = element.items
                  .map((item) => ({ text: item, options: { bullet: true, breakLine: true } }));
                pptxSlide.addText(bulletText, {
                  x: 0.5,
                  y: yPos,
                  w: 9,
                  h: element.items.length * 0.4,
                  fontSize: 14,
                });
                yPos += element.items.length * 0.4 + 0.2;
              }
              break;

            case "table":
              if (element.rows && element.rows.length > 0) {
                const tableRows = element.rows.map((row) =>
                  row.map((cell) => ({
                    text: cell,
                    options: { fontSize: 12 },
                  }))
                );
                pptxSlide.addTable(tableRows, {
                  x: 0.5,
                  y: yPos,
                  w: 9,
                  border: { type: "solid", pt: 1, color: "CCCCCC" },
                  colW: Array(element.rows[0].length).fill(9 / element.rows[0].length),
                });
                yPos += element.rows.length * 0.4 + 0.3;
              }
              break;

            case "image": {
              if (element.path && existsSync(element.path)) {
                const imgBuffer = readFileSync(element.path);
                const rawDims = getImageDimensions(imgBuffer, element.path);
                const widthInches = element.widthInches || 6;
                const heightInches = (rawDims.height / rawDims.width) * widthInches;
                pptxSlide.addImage({
                  path: element.path,
                  x: 0.5,
                  y: yPos,
                  w: widthInches,
                  h: heightInches,
                });
                yPos += heightInches + 0.2;
              }
              break;
            }
          }
        }
      }

      await pptx.writeFile({ fileName: outputPath });

      return {
        content: [
          {
            type: "text",
            text: `PPTX file created successfully: ${outputPath}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error creating PPTX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== XLSX TOOLS ====================

server.tool(
  "create_xlsx",
  "Create an Excel spreadsheet (XLSX) with sheets and data",
  {
    outputPath: z.string().describe("Output file path for the XLSX file"),
    sheets: z
      .array(
        z.object({
          name: z.string().describe("Sheet name"),
          headers: z.array(z.string()).optional().describe("Column headers"),
          rows: z
            .array(z.array(z.union([z.string(), z.number()])))
            .optional()
            .describe("Data rows"),
          columnWidths: z
            .array(z.number())
            .optional()
            .describe("Column widths in characters"),
        })
      )
      .describe("Array of sheets"),
  },
  async ({ outputPath, sheets }) => {
    try {
      const workbook = new ExcelJS.Workbook();
      workbook.creator = "Tawaz MCP";

      for (const sheetData of sheets) {
        const sheet = workbook.addWorksheet(sheetData.name);

        // Set column widths if provided
        if (sheetData.columnWidths) {
          sheet.columns = sheetData.columnWidths.map((width) => ({ width }));
        }

        // Add headers if provided
        if (sheetData.headers && sheetData.headers.length > 0) {
          const headerRow = sheet.addRow(sheetData.headers);
          headerRow.font = { bold: true };
          headerRow.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FF0066CC" },
          };
          headerRow.font = { bold: true, color: { argb: "FFFFFFFF" } };

          // Auto-filter on headers
          sheet.autoFilter = {
            from: { row: 1, column: 1 },
            to: { row: 1, column: sheetData.headers.length },
          };
        }

        // Add data rows
        if (sheetData.rows) {
          for (const row of sheetData.rows) {
            sheet.addRow(row);
          }
        }

        // Add borders to all cells
        sheet.eachRow((row) => {
          row.eachCell((cell) => {
            cell.border = {
              top: { style: "thin" },
              left: { style: "thin" },
              bottom: { style: "thin" },
              right: { style: "thin" },
            };
          });
        });
      }

      await workbook.xlsx.writeFile(outputPath);

      return {
        content: [
          {
            type: "text",
            text: `XLSX file created successfully: ${outputPath}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error creating XLSX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== EDIT DOCX TOOL ====================

server.tool(
  "edit_docx",
  "Edit an existing Word document (DOCX) - add content, replace text, or modify",
  {
    inputPath: z.string().describe("Path to the existing DOCX file"),
    outputPath: z.string().optional().describe("Output path (defaults to overwriting input)"),
    operations: z
      .array(
        z.object({
          action: z
            .enum(["append", "prepend", "replace", "replaceAll"])
            .describe("Edit action"),
          findText: z.string().optional().describe("Text to find (for replace actions)"),
          content: z
            .array(
              z.object({
                type: z.enum(["heading", "paragraph", "bullet", "table", "image"]).describe("Content type"),
                text: z.string().optional().describe("Text content"),
                level: z.number().optional().describe("Heading level (1-3)"),
                bold: z.boolean().optional().describe("Bold formatting"),
                italic: z.boolean().optional().describe("Italic formatting"),
                color: z.string().optional().describe("Text color"),
                size: z.number().optional().describe("Font size"),
                rows: z
                  .array(z.array(z.string()))
                  .optional()
                  .describe("Table rows"),
                path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file"),
                maxWidthInches: z.number().optional().describe("For type 'image': max display width in inches (default: 6)"),
              })
            )
            .optional()
            .describe("Content to add or use for replacement"),
        })
      )
      .describe("Array of edit operations"),
  },
  async ({ inputPath, outputPath, operations }) => {
    try {
      if (!existsSync(inputPath)) {
        return {
          content: [{ type: "text", text: `File not found: ${inputPath}` }],
          isError: true,
        };
      }

      // Read the existing .docx (a zip archive) and pull out its
      // main document part.
      const buffer = await readFile(inputPath);
      const zip = await JSZip.loadAsync(buffer);
      const docXmlPath = "word/document.xml";
      const docFile = zip.file(docXmlPath);
      if (!docFile) {
        return {
          content: [{ type: "text", text: `Error editing DOCX: ${inputPath} does not contain ${docXmlPath} — is it a valid .docx?` }],
          isError: true,
        };
      }
      let xml = await docFile.async("string");
      const docXmlRef = { value: xml };

      // Process operations directly against the document XML.
      for (const op of operations) {
        switch (op.action) {
          case "append": {
            const insertXml = await blocksToXmlAsync(zip, docXmlRef, op.content);
            xml = docXmlRef.value;
            // Insert right before <w:sectPr> (the required last child of
            // <w:body>) if present, otherwise right before </w:body>.
            if (xml.includes("<w:sectPr")) {
              xml = xml.replace(/<w:sectPr/, insertXml + "<w:sectPr");
            } else {
              xml = xml.replace("</w:body>", insertXml + "</w:body>");
            }
            docXmlRef.value = xml;
            break;
          }
          case "prepend": {
            const insertXml = await blocksToXmlAsync(zip, docXmlRef, op.content);
            xml = docXmlRef.value;
            xml = xml.replace("<w:body>", "<w:body>" + insertXml);
            docXmlRef.value = xml;
            break;
          }
          case "replace":
          case "replaceAll": {
            if (!op.findText) break;
            const find = op.findText;
            // Text lives inside <w:t ...>...</w:t> runs. Replace within
            // each run's text content individually. Note: this can't
            // reach text that Word has split across multiple runs
            // (e.g. after manual formatting edits in Word itself).
            const replacementText = (op.content && op.content[0] && op.content[0].text) || "";
            let firstDone = false;
            xml = docXmlRef.value.replace(/(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)/g, (match, open, inner, close) => {
              if (op.action === "replace" && firstDone) return match;
              if (!inner.includes(find)) return match;
              firstDone = true;
              const newInner =
                op.action === "replaceAll"
                  ? inner.split(find).join(xmlEscape(replacementText))
                  : inner.replace(find, xmlEscape(replacementText));
              return open + newInner + close;
            });
            docXmlRef.value = xml;
            break;
          }
        }
      }
      xml = docXmlRef.value;

      // Write the modified document.xml back into the zip and repack.
      zip.file(docXmlPath, xml);
      const newBuffer = await zip.generateAsync({ type: "nodebuffer" });
      const outputPathResolved = outputPath || inputPath;
      writeFileSync(outputPathResolved, newBuffer);

      return {
        content: [
          {
            type: "text",
            text: `DOCX edited successfully: ${outputPathResolved}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error editing DOCX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

server.tool(
  "read_docx",
  "Read an existing Word document (DOCX) and return its content as structured blocks (headings, paragraphs, bullets, tables) — the same format used by create_docx/edit_docx",
  {
    filePath: z.string().describe("Path to the DOCX file to read"),
  },
  async ({ filePath }) => {
    try {
      if (!existsSync(filePath)) {
        return {
          content: [{ type: "text", text: `File not found: ${filePath}` }],
          isError: true,
        };
      }
      const buffer = await readFile(filePath);
      const zip = await JSZip.loadAsync(buffer);
      const docFile = zip.file("word/document.xml");
      if (!docFile) {
        return {
          content: [{ type: "text", text: `Error reading DOCX: ${filePath} does not contain word/document.xml — is it a valid .docx?` }],
          isError: true,
        };
      }
      const xml = await docFile.async("string");
      const blocks = parseDocxBodyToBlocks(xml);

      return {
        content: [{ type: "text", text: JSON.stringify({ success: true, content: blocks }, null, 2) }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error reading DOCX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== EDIT PPTX TOOL ====================

server.tool(
  "edit_pptx",
  "Edit an existing PowerPoint (PPTX): add, update, or delete slides. Existing slides not touched by an operation are preserved exactly as-is — this does not rebuild the whole deck.",
  {
    inputPath: z.string().describe("Path to the existing PPTX file"),
    outputPath: z.string().optional().describe("Output path (defaults to overwriting input)"),
    addSlides: z
      .array(
        z.object({
          title: z.string().describe("Slide title"),
          content: z
            .array(
              z.object({
                type: z.enum(["text", "bullet", "table", "image"]).describe("Content type"),
                text: z.string().optional().describe("Text content"),
                items: z.array(z.string()).optional().describe("Bullet items"),
                rows: z.array(z.array(z.string())).optional().describe("Table rows"),
                path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file"),
                widthInches: z.number().optional().describe("For type 'image': display width in inches (default: 5)"),
              })
            )
            .describe("Slide content"),
          position: z.number().optional().describe("Position to insert slide (0-based, default: end)"),
        })
      )
      .optional()
      .describe("Slides to add"),
    updateSlides: z
      .array(
        z.object({
          index: z.number().describe("0-based index of the existing slide to replace"),
          title: z.string().describe("New slide title"),
          content: z
            .array(
              z.object({
                type: z.enum(["text", "bullet", "table", "image"]).describe("Content type"),
                text: z.string().optional().describe("Text content"),
                items: z.array(z.string()).optional().describe("Bullet items"),
                rows: z.array(z.array(z.string())).optional().describe("Table rows"),
                path: z.string().optional().describe("For type 'image': filesystem path to a PNG or JPEG file"),
                widthInches: z.number().optional().describe("For type 'image': display width in inches (default: 5)"),
              })
            )
            .describe("New slide content — replaces the slide's existing content entirely"),
        })
      )
      .optional()
      .describe("Slides to replace in place, by index"),
    deleteSlideIndexes: z
      .array(z.number())
      .optional()
      .describe("0-based indexes of slides to remove"),
  },
  async ({ inputPath, outputPath, addSlides, updateSlides, deleteSlideIndexes }) => {
    try {
      if (!existsSync(inputPath)) {
        return {
          content: [{ type: "text", text: `File not found: ${inputPath}` }],
          isError: true,
        };
      }

      const buffer = await readFile(inputPath);
      const zip = await JSZip.loadAsync(buffer);

      // Deletions first, and in descending index order, so earlier
      // deletions don't shift the indexes of ones still to come.
      for (const idx of [...(deleteSlideIndexes || [])].sort((a, b) => b - a)) {
        await deleteSlideFromPptxZip(zip, idx);
      }

      for (const slide of updateSlides || []) {
        await updateSlideInPptxZip(zip, slide.index, slide.title, slide.content);
      }

      for (const slide of addSlides || []) {
        await addSlideToPptxZip(zip, slide.title, slide.content, slide.position);
      }

      const newBuffer = await zip.generateAsync({ type: "nodebuffer" });
      const outputPathResolved = outputPath || inputPath;
      writeFileSync(outputPathResolved, newBuffer);

      const summary = [
        deleteSlideIndexes?.length ? `deleted ${deleteSlideIndexes.length} slide(s)` : null,
        updateSlides?.length ? `updated ${updateSlides.length} slide(s)` : null,
        addSlides?.length ? `added ${addSlides.length} slide(s)` : null,
      ].filter(Boolean).join(", ") || "no changes requested";

      return {
        content: [
          {
            type: "text",
            text: `PPTX edited successfully (${summary}): ${outputPathResolved}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error editing PPTX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

server.tool(
  "read_pptx",
  "Read an existing PowerPoint (PPTX) and return each slide's title and text content, in the same order they appear in the deck",
  {
    filePath: z.string().describe("Path to the PPTX file to read"),
  },
  async ({ filePath }) => {
    try {
      if (!existsSync(filePath)) {
        return {
          content: [{ type: "text", text: `File not found: ${filePath}` }],
          isError: true,
        };
      }
      const buffer = await readFile(filePath);
      const zip = await JSZip.loadAsync(buffer);
      const slides = await readPptxStructured(zip);

      return {
        content: [{ type: "text", text: JSON.stringify({ success: true, slideCount: slides.length, slides }, null, 2) }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error reading PPTX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== EDIT XLSX TOOL ====================

server.tool(
  "edit_xlsx",
  "Edit an existing Excel spreadsheet (XLSX) - add rows, update cells, add sheets",
  {
    inputPath: z.string().describe("Path to the existing XLSX file"),
    outputPath: z.string().optional().describe("Output path (defaults to overwriting input)"),
    operations: z
      .array(
        z.object({
          action: z
            .enum(["addSheet", "addRows", "updateCell", "deleteSheet"])
            .describe("Edit action"),
          sheetName: z.string().describe("Target sheet name"),
          headers: z.array(z.string()).optional().describe("Headers for new sheet"),
          rows: z
            .array(z.array(z.union([z.string(), z.number()])))
            .optional()
            .describe("Rows to add"),
          cell: z
            .object({
              row: z.number().describe("Row number (1-based)"),
              col: z.union([z.string(), z.number()]).describe("Column (letter or number)"),
              value: z.union([z.string(), z.number()]).describe("New value"),
            })
            .optional()
            .describe("Cell to update"),
        })
      )
      .describe("Array of edit operations"),
  },
  async ({ inputPath, outputPath, operations }) => {
    try {
      if (!existsSync(inputPath)) {
        return {
          content: [{ type: "text", text: `File not found: ${inputPath}` }],
          isError: true,
        };
      }

      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(inputPath);

      for (const op of operations) {
        switch (op.action) {
          case "addSheet": {
            const newSheet = workbook.addWorksheet(op.sheetName);
            if (op.headers && op.headers.length > 0) {
              const headerRow = newSheet.addRow(op.headers);
              headerRow.font = { bold: true };
              headerRow.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FF0066CC" },
              };
              headerRow.font = { bold: true, color: { argb: "FFFFFFFF" } };
            }
            if (op.rows) {
              for (const row of op.rows) {
                newSheet.addRow(row);
              }
            }
            break;
          }
          case "addRows": {
            const sheet = workbook.getWorksheet(op.sheetName);
            if (sheet && op.rows) {
              for (const row of op.rows) {
                sheet.addRow(row);
              }
            }
            break;
          }
          case "updateCell": {
            const sheet = workbook.getWorksheet(op.sheetName);
            if (sheet && op.cell) {
              const cell = sheet.getCell(op.cell.row, op.cell.col);
              cell.value = op.cell.value;
            }
            break;
          }
          case "deleteSheet": {
            const sheet = workbook.getWorksheet(op.sheetName);
            if (sheet) {
              workbook.removeWorksheet(sheet.id);
            }
            break;
          }
        }
      }

      const outputPathResolved = outputPath || inputPath;
      await workbook.xlsx.writeFile(outputPathResolved);

      return {
        content: [
          {
            type: "text",
            text: `XLSX edited successfully: ${outputPathResolved}`,
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error editing XLSX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

server.tool(
  "read_xlsx",
  "Read an existing Excel workbook (XLSX) and return each sheet's headers and row data as structured JSON",
  {
    filePath: z.string().describe("Path to the XLSX file to read"),
    sheetName: z.string().optional().describe("Only read this sheet (default: all sheets)"),
  },
  async ({ filePath, sheetName }) => {
    try {
      if (!existsSync(filePath)) {
        return {
          content: [{ type: "text", text: `File not found: ${filePath}` }],
          isError: true,
        };
      }
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.readFile(filePath);

      const sheets = [];
      workbook.eachSheet((worksheet) => {
        if (sheetName && worksheet.name !== sheetName) return;
        const rows = [];
        worksheet.eachRow((row) => {
          // .values is 1-indexed with a leading empty slot — drop it.
          rows.push(row.values.slice(1).map((v) => (v === undefined || v === null ? "" : String(v))));
        });
        sheets.push({
          name: worksheet.name,
          headers: rows[0] || [],
          rows: rows.slice(1),
        });
      });

      if (sheetName && sheets.length === 0) {
        return {
          content: [{ type: "text", text: `Sheet "${sheetName}" not found in ${filePath}` }],
          isError: true,
        };
      }

      return {
        content: [{ type: "text", text: JSON.stringify({ success: true, sheets }, null, 2) }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error reading XLSX: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== HELPER FUNCTIONS ====================

function createParagraphFromBlock(block) {
  switch (block.type) {
    case "heading": {
      const headingLevel =
        block.level === 1
          ? HeadingLevel.HEADING_1
          : block.level === 2
            ? HeadingLevel.HEADING_2
            : HeadingLevel.HEADING_3;
      return new Paragraph({
        children: [new TextRun({ text: block.text || "", bold: true })],
        heading: headingLevel,
      });
    }
    case "paragraph":
      return new Paragraph({
        children: [
          new TextRun({
            text: block.text || "",
            bold: block.bold,
            italics: block.italic,
            color: block.color,
            size: block.size,
          }),
        ],
      });
    case "bullet":
      return new Paragraph({
        children: [new TextRun({ text: block.text || "" })],
        bullet: { level: block.level || 0 },
      });
    case "table": {
      if (block.rows && block.rows.length > 0) {
        const tableRows = block.rows.map(
          (row, rowIdx) =>
            new TableRow({
              children: row.map(
                (cell) =>
                  new TableCell({
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({
                            text: cell,
                            bold: rowIdx === 0,
                          }),
                        ],
                      }),
                    ],
                  })
              ),
            })
        );
        return new Table({
          rows: tableRows,
          width: { size: 100, type: WidthType.PERCENTAGE },
        });
      }
      return new Paragraph({});
    }
    default:
      return new Paragraph({});
  }
}

// ==================== DOCUSTUDIO - DIAGRAM TOOLS ====================

server.tool(
  "create_diagram",
  "Generate diagrams (flowchart, org chart, mind map) using Graphviz",
  {
    type: z
      .enum(["flowchart", "orgchart", "mindmap", "mermaid"])
      .describe("Diagram type"),
    output: z.string().describe("Output file path (without extension)"),
    title: z.string().optional().describe("Diagram title"),
    data: z.string().describe("Diagram data (text description or JSON)"),
  },
  async ({ type, output, title, data }) => {
    try {
      const result = await runPythonScript(
        "diagrams.py",
        [type, data, output],
        30000
      );

      const outputResult = JSON.parse(result.trim());

      if (outputResult.success) {
        return {
          content: [
            {
              type: "text",
              text: `Generated ${type} diagram: ${outputResult.output}`,
            },
          ],
        };
      } else {
        return {
          content: [{ type: "text", text: `Error: ${outputResult.error}` }],
          isError: true,
        };
      }
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error generating diagram: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== DOCUSTUDIO - CHART TOOLS ====================

server.tool(
  "create_chart",
  "Generate charts (bar, line, scatter, pie, heatmap) from data using Matplotlib",
  {
    type: z
      .enum(["bar", "line", "scatter", "pie", "heatmap", "grouped_bar"])
      .describe("Chart type"),
    output: z.string().describe("Output file path (without extension)"),
    title: z.string().optional().describe("Chart title"),
    data: z.string().describe("Chart data as JSON"),
    xlabel: z.string().optional().describe("X-axis label"),
    ylabel: z.string().optional().describe("Y-axis label"),
  },
  async ({ type, output, title, data, xlabel, ylabel }) => {
    try {
      const result = await runPythonScript(
        "charts.py",
        [type, data, output, title || "Chart", xlabel || "X", ylabel || "Y"],
        30000
      );

      const outputResult = JSON.parse(result.trim());

      if (outputResult.success) {
        return {
          content: [
            {
              type: "text",
              text: `Generated ${type} chart: ${outputResult.output}`,
            },
          ],
        };
      } else {
        return {
          content: [{ type: "text", text: `Error: ${outputResult.error}` }],
          isError: true,
        };
      }
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error generating chart: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== DOCUSTUDIO - CITATION TOOLS ====================

server.tool(
  "parse_references",
  "Parse citation files (BibTeX, RIS, JSON) and extract metadata",
  {
    inputPath: z.string().describe("Path to citation file"),
    format: z
      .enum(["bibtex", "ris", "json"])
      .describe("Citation file format"),
  },
  async ({ inputPath, format }) => {
    try {
      const result = await runPythonScript("citations.py", [`parse_${format}`, inputPath]);

      return {
        content: [{ type: "text", text: result }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error parsing references: ${error.message}` }],
        isError: true,
      };
    }
  }
);

server.tool(
  "generate_bibliography",
  "Generate a formatted bibliography from parsed references. Returns both plain text and ready-to-use content blocks that can be passed straight into create_docx/edit_docx's `content` field to insert a References section.",
  {
    references: z.string().describe("JSON array of parsed references"),
    style: z
      .enum(["apa", "mla", "chicago", "ieee"])
      .optional()
      .describe("Citation style (default: apa)"),
    outputPath: z.string().optional().describe("Output file path for bibliography"),
  },
  async ({ references, style, outputPath }) => {
    try {
      const result = await runPythonScript("citations.py", [
        "generate_bib",
        references,
        outputPath || "", // empty string, NOT "stdout" — Python only writes a
        // file when output_path is truthy; passing the literal string
        // "stdout" previously caused it to write an actual file named
        // "stdout" into the working directory whenever no path was given.
        style || "apa",
      ]);

      // Also return the bibliography as ready-to-use content blocks
      // (the same schema create_docx/edit_docx accept), so a caller can
      // splice a "References" section straight into a document without
      // manually reformatting the plain-text bibliography themselves.
      let contentBlocks = null;
      try {
        const parsed = JSON.parse(result);
        if (parsed.success && parsed.bibliography) {
          contentBlocks = parsed.bibliography
            .split(/\n\n+/)
            .filter((entry) => entry.trim() !== "")
            .map((entry) => ({ type: "paragraph", text: entry.trim() }));
        }
      } catch {
        // If parsing fails for any reason, just fall back to returning
        // the raw Python output below — contentBlocks stays null.
      }

      const resultObj = JSON.parse(result);
      if (contentBlocks) resultObj.contentBlocks = contentBlocks;

      return {
        content: [{ type: "text", text: JSON.stringify(resultObj, null, 2) }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error generating bibliography: ${error.message}` }],
        isError: true,
      };
    }
  }
);

server.tool(
  "format_citation",
  "Format a single citation in the specified style",
  {
    reference: z.string().describe("JSON object with reference fields"),
    style: z
      .enum(["apa", "mla", "chicago", "ieee"])
      .optional()
      .describe("Citation style (default: apa)"),
    refNumber: z.number().optional().describe("Reference number for IEEE style"),
  },
  async ({ reference, style, refNumber }) => {
    try {
      const result = await runPythonScript("citations.py", [
        "format_citation",
        reference,
        "", // output_path is unused by the format_citation action
        style || "apa",
      ]);

      return {
        content: [{ type: "text", text: result }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error formatting citation: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== DOCUSTUDIO - PROJECT TOOLS ====================

server.tool(
  "create_project_structure",
  "Create a research project folder structure with assets, citations, documents",
  {
    projectName: z.string().describe("Project name"),
    basePath: z.string().describe("Base path for the project"),
  },
  async ({ projectName, basePath }) => {
    try {
      const result = await runPythonScript("utils.py", ["create_project", basePath, projectName]);

      return {
        content: [{ type: "text", text: result }],
      };
    } catch (error) {
      return {
        content: [
          { type: "text", text: `Error creating project: ${error.message}` },
        ],
        isError: true,
      };
    }
  }
);

server.tool(
  "search_in_folder",
  "Search for a term across all documents in a folder",
  {
    folderPath: z.string().describe("Path to search"),
    searchTerm: z.string().describe("Term to search for"),
    fileTypes: z
      .array(z.string())
      .optional()
      .describe("File types to search (default: .docx, .pptx, .xlsx)"),
  },
  async ({ folderPath, searchTerm }) => {
    try {
      const result = await runPythonScript(
        "utils.py",
        ["search", folderPath, searchTerm],
        30000
      );

      return {
        content: [{ type: "text", text: result }],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error searching: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// ==================== UTILITY TOOLS ====================

server.tool(
  "get_file_info",
  "Get information about an Office file",
  {
    filePath: z.string().describe("Path to the Office file"),
  },
  async ({ filePath }) => {
    try {
      if (!existsSync(filePath)) {
        return {
          content: [{ type: "text", text: `File not found: ${filePath}` }],
          isError: true,
        };
      }

      const stats = await import("fs/promises").then((fs) => fs.stat(filePath));
      const ext = filePath.split(".").pop().toLowerCase();

      const info = {
        path: filePath,
        extension: ext,
        size: stats.size,
        sizeFormatted: `${(stats.size / 1024).toFixed(2)} KB`,
        created: stats.birthtime,
        modified: stats.mtime,
      };

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(info, null, 2),
          },
        ],
      };
    } catch (error) {
      return {
        content: [{ type: "text", text: `Error getting file info: ${error.message}` }],
        isError: true,
      };
    }
  }
);

// Start the server
async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("Tawaz MCP server running on stdio");
}

main().catch(console.error);
