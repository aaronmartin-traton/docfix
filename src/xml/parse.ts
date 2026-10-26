import { DocxError } from '../errors.ts';
import type { XmlAttr, XmlDocument, XmlElement, XmlNode, XmlText } from './types.ts';

const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const XMLNS_NS = 'http://www.w3.org/2000/xmlns/';
const decoder = new TextDecoder('utf-8', { fatal: true });

interface RawAttr {
  readonly name: string;
  readonly value: string;
  readonly start: number;
  readonly end: number;
}

interface MutableElement extends XmlElement {
  readonly attrs: XmlAttr[];
  readonly children: XmlNode[];
  openEnd: number;
  closeStart: number;
  end: number;
}

function isWhitespace(byte: number): boolean {
  return byte === 0x20 || byte === 0x09 || byte === 0x0a || byte === 0x0d;
}

function isNameEnd(byte: number): boolean {
  return byte === 0x20 || byte === 0x09 || byte === 0x0a || byte === 0x0d
    || byte === 0x2f || byte === 0x3e || byte === 0x3d || byte === 0x3c
    || byte === 0x3f || byte === 0x22 || byte === 0x27;
}

function isXmlNameStart(codePoint: number): boolean {
  return codePoint === 0x3a || codePoint === 0x5f
    || (codePoint >= 0x41 && codePoint <= 0x5a)
    || (codePoint >= 0x61 && codePoint <= 0x7a)
    || (codePoint >= 0xc0 && codePoint <= 0xd6)
    || (codePoint >= 0xd8 && codePoint <= 0xf6)
    || (codePoint >= 0xf8 && codePoint <= 0x2ff)
    || (codePoint >= 0x370 && codePoint <= 0x37d)
    || (codePoint >= 0x37f && codePoint <= 0x1fff)
    || (codePoint >= 0x200c && codePoint <= 0x200d)
    || (codePoint >= 0x2070 && codePoint <= 0x218f)
    || (codePoint >= 0x2c00 && codePoint <= 0x2fef)
    || (codePoint >= 0x3001 && codePoint <= 0xd7ff)
    || (codePoint >= 0xf900 && codePoint <= 0xfdcf)
    || (codePoint >= 0xfdf0 && codePoint <= 0xfffd)
    || (codePoint >= 0x10000 && codePoint <= 0xeffff);
}

function isXmlNameCharacter(codePoint: number): boolean {
  return isXmlNameStart(codePoint) || codePoint === 0x2d || codePoint === 0x2e
    || (codePoint >= 0x30 && codePoint <= 0x39) || codePoint === 0xb7
    || (codePoint >= 0x300 && codePoint <= 0x36f)
    || (codePoint >= 0x203f && codePoint <= 0x2040);
}

function validXmlName(name: string): boolean {
  let first = true;

  for (const character of name) {
    const codePoint = character.codePointAt(0);

    if (codePoint === undefined || !(first ? isXmlNameStart(codePoint) : isXmlNameCharacter(codePoint))) {
      return false;
    }

    first = false;
  }

  return !first;
}

function validXmlCodePoint(codePoint: number): boolean {
  return codePoint === 0x09 || codePoint === 0x0a || codePoint === 0x0d
    || (codePoint >= 0x20 && codePoint <= 0xd7ff)
    || (codePoint >= 0xe000 && codePoint <= 0xfffd)
    || (codePoint >= 0x10000 && codePoint <= 0x10ffff);
}

function byteDescription(source: Uint8Array, offset: number): string {
  if (offset >= source.length) {
    return 'end of input';
  }

  const byte = source[offset];

  if (byte === undefined) {
    return 'end of input';
  }

  if (byte >= 0x20 && byte <= 0x7e) {
    return `byte '${String.fromCharCode(byte)}'`;
  }

  return `byte 0x${byte.toString(16).padStart(2, '0')}`;
}

function syntaxError(source: Uint8Array, offset: number, expected: string, found?: string): never {
  const actual = found ?? byteDescription(source, offset);
  throw new DocxError(
    'XML_SYNTAX',
    `XML syntax error at byte ${offset}: expected ${expected}, found ${actual}`,
  );
}

function decodeSlice(source: Uint8Array, start: number, end: number): string {
  try {
    return decoder.decode(source.subarray(start, end));
  } catch {
    syntaxError(source, start, 'valid UTF-8', 'invalid UTF-8');
  }
}

function decodeValue(source: Uint8Array, start: number, end: number): string {
  let ampersand = end;

  for (let index = start; index < end; index += 1) {
    const byte = source[index];

    if (byte !== undefined && byte < 0x20 && !isWhitespace(byte)) {
      syntaxError(source, index, 'XML character', `byte 0x${byte.toString(16).padStart(2, '0')}`);
    }

    if (byte === 0x26 && ampersand === end) {
      ampersand = index;
    }
  }

  if (ampersand === end) {
    return decodeSlice(source, start, end);
  }

  const pieces: string[] = [];
  let pieceStart = start;
  let cursor = ampersand;

  while (cursor < end) {
    if (source[cursor] !== 0x26) {
      cursor += 1;
      continue;
    }

    pieces.push(decodeSlice(source, pieceStart, cursor));
    const entityStart = cursor;
    cursor += 1;

    while (cursor < end && source[cursor] !== 0x3b) {
      cursor += 1;
    }

    if (cursor === end) {
      syntaxError(source, entityStart, "';' ending entity reference", 'end of value');
    }

    const body = decodeSlice(source, entityStart + 1, cursor);
    pieces.push(decodeEntity(source, entityStart, body));
    cursor += 1;
    pieceStart = cursor;
  }

  pieces.push(decodeSlice(source, pieceStart, end));

  return pieces.join('');
}

function decodeEntity(source: Uint8Array, offset: number, body: string): string {
  switch (body) {
    case 'amp':
      return '&';
    case 'lt':
      return '<';
    case 'gt':
      return '>';
    case 'apos':
      return "'";
    case 'quot':
      return '"';
    default:
      break;
  }

  if (!body.startsWith('#')) {
    syntaxError(source, offset, 'predefined or numeric entity', `entity '&${body};'`);
  }

  const hexadecimal = body.startsWith('#x');
  const digits = body.slice(hexadecimal ? 2 : 1);

  if (digits.length === 0) {
    syntaxError(source, offset, 'numeric entity digits', `entity '&${body};'`);
  }

  let codePoint = 0;

  for (let index = 0; index < digits.length; index += 1) {
    const character = digits.charCodeAt(index);
    let digit: number;

    if (character >= 0x30 && character <= 0x39) {
      digit = character - 0x30;
    } else if (hexadecimal && character >= 0x41 && character <= 0x46) {
      digit = character - 0x41 + 10;
    } else if (hexadecimal && character >= 0x61 && character <= 0x66) {
      digit = character - 0x61 + 10;
    } else {
      syntaxError(source, offset, 'valid numeric entity digits', `entity '&${body};'`);
    }

    const base = hexadecimal ? 16 : 10;

    if (codePoint > Math.floor((0x10ffff - digit) / base)) {
      syntaxError(source, offset, 'Unicode scalar value', `entity '&${body};'`);
    }

    codePoint = (codePoint * base) + digit;
  }

  if (!validXmlCodePoint(codePoint)) {
    syntaxError(source, offset, 'XML character reference', `entity '&${body};'`);
  }

  return String.fromCodePoint(codePoint);
}

interface NameParts {
  readonly prefix: string;
  readonly local: string;
}


function splitName(source: Uint8Array, offset: number, name: string): NameParts {
  const colon = name.indexOf(':');

  if (colon === -1) {
    if (name.length === 0) {
      syntaxError(source, offset, 'XML name', 'empty name');
    }

    return { prefix: '', local: name };
  }

  if (colon === 0 || colon === name.length - 1 || name.indexOf(':', colon + 1) !== -1) {
    syntaxError(source, offset, 'qualified XML name', `name '${name}'`);
  }

  return { prefix: name.slice(0, colon), local: name.slice(colon + 1) };
}

class XmlParser {
  private cursor = 0;
  private root: MutableElement | undefined;
  private readonly openElements: MutableElement[] = [];
  private readonly namespaceUndo: [string, string | undefined][] = [];
  private readonly namespaceFrameStarts: number[] = [];
  private readonly namespaces = new Map<string, string>();

  constructor(private readonly source: Uint8Array) {
    this.namespaces.set('', '');
    this.namespaces.set('xml', XML_NS);

    if (source.length >= 3 && source[0] === 0xef && source[1] === 0xbb && source[2] === 0xbf) {
      this.cursor = 3;
    }
  }

  parse(): XmlDocument {
    while (this.cursor < this.source.length) {
      if (this.source[this.cursor] === 0x3c) {
        this.parseMarkup();
      } else {
        this.parseText();
      }
    }

    const unclosed = this.openElements[this.openElements.length - 1];

    if (unclosed !== undefined) {
      syntaxError(this.source, this.source.length, `closing tag </${unclosed.name}>`, 'end of input');
    }

    if (this.root === undefined) {
      syntaxError(this.source, this.source.length, 'document element', 'end of input');
    }

    const root = this.root;

    return {
      source: this.source,
      root,
      text: (start: number, end: number): string => decodeSlice(this.source, start, end),
    };
  }

  private parseMarkup(): void {
    if (this.matches('<!--')) {
      this.skipComment();

      return;
    }

    if (this.matches('<?')) {
      this.skipProcessingInstruction();

      return;
    }

    if (this.matches('<![CDATA[')) {
      this.parseCdata();

      return;
    }

    if (this.matches('</')) {
      this.parseCloseTag();

      return;
    }

    if (this.matches('<!DOCTYPE')) {
      this.skipDoctype();

      return;
    }

    if (this.matches('<!')) {
      syntaxError(this.source, this.cursor, 'element, comment, PI, CDATA, or doctype', "declaration '<!'");
    }

    this.parseStartTag();
  }

  private parseText(): void {
    const start = this.cursor;

    while (this.cursor < this.source.length) {
      const byte = this.source[this.cursor];

      if (byte === 0x3c) {
        break;
      }

      if (byte === 0x5d && this.matches(']]>')) {
        syntaxError(this.source, this.cursor, 'character data without ]]>', "']]>'");
      }

      this.cursor += 1;
    }

    if (this.openElements.length === 0) {
      for (let index = start; index < this.cursor; index += 1) {
        const byte = this.source[index];

        if (byte !== undefined && !isWhitespace(byte)) {
          syntaxError(this.source, index, 'document whitespace or markup', byteDescription(this.source, index));
        }
      }

      return;
    }

    if (start !== this.cursor) {
      const text: XmlText = {
        kind: 'text',
        start,
        end: this.cursor,
        value: decodeValue(this.source, start, this.cursor),
        cdata: false,
      };

      const parent = this.openElements[this.openElements.length - 1];

      if (parent !== undefined) {
        parent.children.push(text);
      }
    }
  }

  private parseStartTag(): void {
    const start = this.cursor;
    this.cursor += 1;
    const nameStart = this.cursor;
    const name = this.readName();
    const rawAttrs: RawAttr[] = [];
    const seenNames = new Set<string>();
    let selfClosing = false;

    while (true) {
      this.skipWhitespace();
      const byte = this.source[this.cursor];

      if (byte === 0x3e) {
        this.cursor += 1;
        break;
      }

      if (byte === 0x2f) {
        this.cursor += 1;

        if (this.source[this.cursor] !== 0x3e) {
          syntaxError(this.source, this.cursor, "'>' after '/'", byteDescription(this.source, this.cursor));
        }

        this.cursor += 1;
        selfClosing = true;
        break;
      }

      if (byte === undefined) {
        syntaxError(this.source, this.cursor, "'>' ending start tag", 'end of input');
      }

      if (byte === 0x3c || byte === 0x3f || byte === 0x22 || byte === 0x27 || byte === 0x3d) {
        syntaxError(this.source, this.cursor, 'attribute name or tag end', byteDescription(this.source, this.cursor));
      }

      const attrStart = this.cursor;
      const attrName = this.readName();

      if (seenNames.has(attrName)) {
        syntaxError(this.source, attrStart, 'unique attribute name', `duplicate attribute '${attrName}'`);
      }

      seenNames.add(attrName);
      this.skipWhitespace();

      if (this.source[this.cursor] !== 0x3d) {
        syntaxError(this.source, this.cursor, "'=' after attribute name", byteDescription(this.source, this.cursor));
      }

      this.cursor += 1;
      this.skipWhitespace();
      const quote = this.source[this.cursor];

      if (quote !== 0x22 && quote !== 0x27) {
        syntaxError(this.source, this.cursor, 'quoted attribute value', byteDescription(this.source, this.cursor));
      }

      this.cursor += 1;
      const valueStart = this.cursor;

      while (this.cursor < this.source.length && this.source[this.cursor] !== quote) {
        if (this.source[this.cursor] === 0x3c) {
          syntaxError(this.source, this.cursor, 'attribute value without <', "'<' in attribute value");
        }

        this.cursor += 1;
      }

      if (this.cursor === this.source.length) {
        syntaxError(this.source, this.cursor, 'closing attribute quote', 'end of input');
      }

      const value = decodeValue(this.source, valueStart, this.cursor);
      this.cursor += 1;
      rawAttrs.push({ name: attrName, value, start: attrStart, end: this.cursor });
    }

    const openEnd = this.cursor;
    const parent = this.openElements[this.openElements.length - 1];
    const namespaceFrameStart = this.namespaceUndo.length;

    for (const attr of rawAttrs) {
      if (attr.name === 'xmlns') {
        if (attr.value === XML_NS || attr.value === XMLNS_NS) {
          syntaxError(this.source, attr.start, 'valid default namespace URI', `attribute '${attr.name}'`);
        }

        this.bindNamespace('', attr.value);
      } else if (attr.name.startsWith('xmlns:')) {
        const prefix = attr.name.slice(6);

        if (prefix === '' || prefix === 'xmlns' || (prefix === 'xml' && attr.value !== XML_NS)
          || (prefix !== 'xml' && (attr.value === XML_NS || attr.value === '')) || attr.value === XMLNS_NS) {
          syntaxError(this.source, attr.start, 'valid namespace declaration', `attribute '${attr.name}'`);
        }

        this.bindNamespace(prefix, attr.value);
      }
    }

    const elementParts = splitName(this.source, nameStart, name);
    const elementNs = this.resolveNamespace(elementParts.prefix, nameStart);

    const element: MutableElement = {
      kind: 'element',
      name,
      ns: elementNs,
      local: elementParts.local,
      attrs: [],
      children: [],
      parent,
      start,
      openEnd,
      closeStart: selfClosing ? openEnd : -1,
      end: selfClosing ? openEnd : -1,
      attr(ns: string, local: string): string | undefined {
        for (const attr of this.attrs) {
          if (attr.ns === ns && attr.local === local) {
            return attr.value;
          }
        }

        return undefined;
      },
    };

    const seenExpandedNames = new Set<string>();

    for (const attr of rawAttrs) {
      const attrParts = splitName(this.source, attr.start, attr.name);
      let ns: string;

      if (attr.name === 'xmlns' || attrParts.prefix === 'xmlns') {
        ns = XMLNS_NS;
      } else {
        ns = this.resolveNamespace(attrParts.prefix, attr.start, true);
      }

      const local = attr.name === 'xmlns' ? 'xmlns' : attrParts.local;
      const expandedName = `${ns.length}:${ns}${local}`;

      if (seenExpandedNames.has(expandedName)) {
        syntaxError(this.source, attr.start, 'unique expanded attribute name', `attribute '${attr.name}'`);
      }

      seenExpandedNames.add(expandedName);
      element.attrs.push({
        name: attr.name,
        ns,
        local,
        value: attr.value,
        start: attr.start,
        end: attr.end,
      });
    }

    if (parent === undefined) {
      if (this.root !== undefined) {
        syntaxError(this.source, start, 'one document element', `element '${name}'`);
      }

      this.root = element;
    } else {
      parent.children.push(element);
    }

    if (selfClosing) {
      this.restoreNamespaces(namespaceFrameStart);
    } else {
      this.openElements.push(element);
      this.namespaceFrameStarts.push(namespaceFrameStart);
    }
  }

  private parseCloseTag(): void {
    const closeStart = this.cursor;
    this.cursor += 2;
    const name = this.readName();
    this.skipWhitespace();

    if (this.source[this.cursor] !== 0x3e) {
      syntaxError(this.source, this.cursor, "'>' ending close tag", byteDescription(this.source, this.cursor));
    }

    this.cursor += 1;

    const element = this.openElements[this.openElements.length - 1];

    if (element === undefined) {
      syntaxError(this.source, closeStart, 'open element', `closing tag </${name}>`);
    }

    if (element.name !== name) {
      syntaxError(this.source, closeStart, `closing tag </${element.name}>`, `closing tag </${name}>`);
    }

    element.closeStart = closeStart;
    element.end = this.cursor;
    this.openElements.pop();
    const namespaceFrameStart = this.namespaceFrameStarts.pop();

    if (namespaceFrameStart !== undefined) {
      this.restoreNamespaces(namespaceFrameStart);
    }
  }

  private parseCdata(): void {
    if (this.openElements.length === 0) {
      syntaxError(this.source, this.cursor, 'CDATA inside the document element', 'CDATA section');
    }

    const start = this.cursor + 9;
    this.cursor = start;

    while (this.cursor < this.source.length) {
      const byte = this.source[this.cursor];

      if (byte === 0x5d && this.matches(']]>')) {
        break;
      }

      if (byte !== undefined && byte < 0x20 && !isWhitespace(byte)) {
        syntaxError(this.source, this.cursor, 'XML character', byteDescription(this.source, this.cursor));
      }

      this.cursor += 1;
    }

    if (this.cursor === this.source.length) {
      syntaxError(this.source, this.cursor, "']]>' ending CDATA section", 'end of input');
    }

    const end = this.cursor;
    const value = decodeSlice(this.source, start, end);
    this.cursor += 3;
    const parent = this.openElements[this.openElements.length - 1];

    if (parent !== undefined) {
      parent.children.push({ kind: 'text', start, end, value, cdata: true });
    }
  }

  private skipComment(): void {
    const commentStart = this.cursor;
    this.cursor += 4;

    while (this.cursor < this.source.length) {
      if (this.matches('-->')) {
        this.cursor += 3;

        return;
      }

      if (this.matches('--')) {
        syntaxError(this.source, this.cursor, "'-->' closing comment", "'--' in comment");
      }

      this.cursor += 1;
    }

    syntaxError(this.source, this.cursor, `comment closing from byte ${commentStart}`, 'end of input');
  }

  private skipProcessingInstruction(): void {
    const start = this.cursor;
    this.cursor += 2;

    while (this.cursor < this.source.length && !this.matches('?>')) {
      this.cursor += 1;
    }

    if (this.cursor === this.source.length) {
      syntaxError(this.source, this.cursor, `?> ending processing instruction from byte ${start}`, 'end of input');
    }

    this.cursor += 2;
  }

  private skipDoctype(): void {
    if (this.openElements.length !== 0 || this.root !== undefined) {
      syntaxError(this.source, this.cursor, 'doctype before document element', 'doctype declaration');
    }

    this.cursor += 9;
    let subsetDepth = 0;
    let quote = 0;

    while (this.cursor < this.source.length) {
      const byte = this.source[this.cursor];

      if (quote !== 0) {
        if (byte === quote) {
          quote = 0;
        }
      } else if (byte === 0x22 || byte === 0x27) {
        quote = byte;
      } else if (byte === 0x5b) {
        subsetDepth += 1;
      } else if (byte === 0x5d && subsetDepth > 0) {
        subsetDepth -= 1;
      } else if (byte === 0x3e && subsetDepth === 0) {
        this.cursor += 1;

        return;
      }

      this.cursor += 1;
    }

    syntaxError(this.source, this.cursor, "'>' ending doctype", 'end of input');
  }

  private readName(): string {
    const start = this.cursor;

    while (this.cursor < this.source.length) {
      const byte = this.source[this.cursor];

      if (byte === undefined || isNameEnd(byte)) {
        break;
      }

      this.cursor += 1;
    }

    if (start === this.cursor) {
      syntaxError(this.source, this.cursor, 'XML name', byteDescription(this.source, this.cursor));
    }

    const name = decodeSlice(this.source, start, this.cursor);

    if (name.includes('&')) {
      syntaxError(this.source, start, 'XML name without entity references', `name '${name}'`);
    }

    if (!validXmlName(name)) {
      syntaxError(this.source, start, 'valid XML name', `name '${name}'`);
    }

    return name;
  }

  private bindNamespace(prefix: string, uri: string): void {
    this.namespaceUndo.push([prefix, this.namespaces.get(prefix)]);
    this.namespaces.set(prefix, uri);
  }

  private restoreNamespaces(frameStart: number): void {
    while (this.namespaceUndo.length > frameStart) {
      const change = this.namespaceUndo.pop();

      if (change === undefined) {
        continue;
      }

      const [prefix, previous] = change;

      if (previous === undefined) {
        this.namespaces.delete(prefix);
      } else {
        this.namespaces.set(prefix, previous);
      }
    }
  }

  private resolveNamespace(prefix: string, offset: number, attribute = false): string {
    if (prefix === '' && attribute) {
      return '';
    }

    const namespace = this.namespaces.get(prefix);

    if (namespace === undefined || (prefix !== '' && namespace === '')) {
      syntaxError(this.source, offset, `namespace declaration for prefix '${prefix}'`, `undeclared prefix '${prefix}'`);
    }

    return namespace;
  }

  private skipWhitespace(): void {
    while (this.cursor < this.source.length) {
      const byte = this.source[this.cursor];

      if (byte === undefined || !isWhitespace(byte)) {
        return;
      }

      this.cursor += 1;
    }
  }

  private matches(value: string): boolean {
    if (this.cursor + value.length > this.source.length) {
      return false;
    }

    for (let index = 0; index < value.length; index += 1) {
      if (this.source[this.cursor + index] !== value.charCodeAt(index)) {
        return false;
      }
    }

    return true;
  }
}

export function parseXml(source: Uint8Array): XmlDocument {
  return new XmlParser(source).parse();
}
