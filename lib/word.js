import { createHash } from 'node:crypto';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { AlignmentType, Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';

const PART = 'word/document.xml';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const START = 'XueshuOutlineStart';
const END = 'XueshuOutlineEnd';
const serializer = new XMLSerializer();

function descendants(node, name) {
  return Array.from(node.getElementsByTagNameNS(W, name));
}

function textOf(node) {
  return descendants(node, 't').map((element) => element.textContent).join('');
}

function element(doc, name, attributes = {}) {
  const node = doc.createElementNS(W, `w:${name}`);
  for (const [key, value] of Object.entries(attributes)) node.setAttributeNS(W, `w:${key}`, String(value));
  return node;
}

function marker(doc, name, id, paragraph) {
  paragraph.appendChild(element(doc, 'bookmarkStart', { name, id }));
  paragraph.appendChild(element(doc, 'bookmarkEnd', { id }));
}

function paragraph(doc, value = '', style = 'Normal') {
  const p = element(doc, 'p');
  const properties = p.appendChild(element(doc, 'pPr'));
  properties.appendChild(element(doc, 'pStyle', { val: style }));
  if (value) {
    const run = p.appendChild(element(doc, 'r'));
    const t = run.appendChild(element(doc, 't'));
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    t.appendChild(doc.createTextNode(value));
  } else {
    properties.appendChild(element(doc, 'spacing', { before: 0, after: 0, line: 20, lineRule: 'exact' }));
  }
  return p;
}

function anchor(body, name) {
  const matches = descendants(body, 'bookmarkStart').filter((node) => node.getAttributeNS(W, 'name') === name);
  if (matches.length !== 1 || matches[0].parentNode.parentNode !== body) {
    throw new Error(`Word 中缺少唯一的章节定位 ${name}。请核对文档版本及其标题。`);
  }
  return matches[0].parentNode;
}

function between(first, last) {
  const nodes = [];
  for (let current = first.nextSibling; current; current = current.nextSibling) {
    if (current === last) return nodes;
    nodes.push(current);
  }
  throw new Error('Word 中的章节顺序发生变化，请先核对标题顺序。');
}

function sectionName(id) {
  return `XueshuSection_${id.replaceAll(/[.-]/g, '_')}`;
}

function revisionName(id) {
  return `XueshuRevision_${id.replaceAll('-', '')}`;
}

async function load(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file(PART)?.async('string');
  if (!xml || /<!DOCTYPE/i.test(xml)) throw new Error('该文件无法读取为普通 Word 文档。');
  const doc = new DOMParser({ onError(level, message) { throw new Error(`${level}: ${message}`); } })
    .parseFromString(xml, 'application/xml');
  const body = descendants(doc, 'body')[0];
  if (!body) throw new Error('Word 文件缺少正文节点。');
  let nextId = Math.max(0, ...descendants(doc, 'bookmarkStart').map((n) => Number(n.getAttributeNS(W, 'id')) || 0)) + 1;
  return {
    doc, body,
    mark(name, p) { marker(doc, name, nextId++, p); },
    save() {
      zip.file(PART, serializer.serializeToString(doc));
      return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    },
  };
}

async function blank(title) {
  const font = { ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: '宋体' };
  const headings = Array.from({ length: 3 }, (_, index) => ({
    id: `Heading${index + 1}`, name: `heading ${index + 1}`, basedOn: 'Normal', next: 'Normal',
    run: { font, bold: true, color: '000000', size: 32 - index * 2 },
    paragraph: { keepNext: true, outlineLevel: index, spacing: { before: 210, after: 140 } },
  }));
  return Packer.toBuffer(new Document({
    styles: {
      default: { document: { run: { font, size: 24 }, paragraph: { spacing: { line: 360 } } } },
      paragraphStyles: [{
        id: 'Normal', name: 'Normal',
        paragraph: { indent: { firstLine: 480 }, alignment: AlignmentType.JUSTIFIED },
      }, {
        id: 'Title', name: 'Title',
        run: { font, bold: true, color: '000000', size: 38 },
      }, ...headings],
    },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 } } },
      children: [
        new Paragraph({ text: title, alignment: AlignmentType.CENTER, spacing: { after: 260 }, style: 'Title' }),
        new Paragraph('{{正文}}'),
      ],
    }],
  }));
}

export async function createWord(title, template) {
  const file = await load(template ?? await blank(title));
  const { body, doc } = file;
  const paragraphs = Array.from(body.childNodes).filter((node) => node.namespaceURI === W && node.localName === 'p');
  const positions = paragraphs.filter((p) => textOf(p).trim() === '{{正文}}');
  if (positions.length !== 1) throw new Error('模板需有一个独立的 {{正文}} 段落，用于插入论文。');
  for (const p of paragraphs.filter((node) => textOf(node).trim() === '{{题目}}')) {
    const [first, ...rest] = descendants(p, 't');
    first.textContent = title;
    for (const node of rest) node.textContent = '';
  }
  const first = paragraph(doc);
  const last = paragraph(doc);
  file.mark(START, first);
  file.mark(END, last);
  body.insertBefore(first, positions[0]);
  body.insertBefore(last, positions[0]);
  body.removeChild(positions[0]);
  return file.save();
}

export async function applyOutline(bytes, sections) {
  const file = await load(bytes);
  const first = anchor(file.body, START);
  const last = anchor(file.body, END);
  for (const node of between(first, last)) file.body.removeChild(node);
  for (const section of sections) {
    const depth = /^\d/.test(section.id) ? section.id.split('.').length : 1;
    const heading = /^\d/.test(section.id) ? `${section.id} ${section.title}` : section.title;
    const p = paragraph(file.doc, heading, `Heading${depth}`);
    file.mark(sectionName(section.id), p);
    file.body.insertBefore(p, last);
  }
  return file.save();
}

function sectionRange(file, sections, id) {
  const position = sections.findIndex((section) => section.id === id);
  if (position === -1) throw new Error('该小节尚未加入已确认的提纲。');
  const start = anchor(file.body, sectionName(id));
  const next = sections[position + 1];
  const end = anchor(file.body, next ? sectionName(next.id) : END);
  const nodes = between(start, end);
  if (nodes.some((node) => node.nodeType === 1 && descendants(node, 'sectPr').length)) {
    throw new Error('目标小节包含手动分节符，请先把分节符移到小节边界。');
  }
  const signature = createHash('sha256').update(nodes.map((node) => serializer.serializeToString(node)).join('')).digest('hex');
  const stamps = nodes.flatMap((node) => node.nodeType === 1 ? descendants(node, 'bookmarkStart') : [])
    .map((node) => node.getAttributeNS(W, 'name'));
  return { nodes, end, signature, stamps };
}

export async function inspectSection(bytes, sections, id) {
  return sectionRange(await load(bytes), sections, id).signature;
}

export async function applySection(bytes, sections, id, draft) {
  const file = await load(bytes);
  const { nodes, end, signature, stamps } = sectionRange(file, sections, id);
  const stamp = revisionName(draft.revision);
  if (stamps.includes(stamp)) return bytes;
  if (signature !== draft.wordSignature) {
    throw new Error('Word 中这个小节在预览后有改动。请核对当前正文后重新预览。');
  }
  for (const node of nodes) file.body.removeChild(node);
  for (const [index, value] of draft.paragraphs.entries()) {
    const p = paragraph(file.doc, value);
    if (index === 0) file.mark(stamp, p);
    file.body.insertBefore(p, end);
  }
  return file.save();
}
