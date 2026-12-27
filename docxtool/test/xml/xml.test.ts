import { describe, expect, test } from 'bun:test';
import { DocxError } from '../../src/errors.ts';
import {
  NS,
  applySplices,
  descendants,
  escapeAttr,
  escapeText,
  parseXml,
} from '../../src/xml/index.ts';
import { canonicalXml } from '../../src/xml/canonical.ts';
import type { XmlElement, XmlText } from '../../src/xml/index.ts';

const encoder = new TextEncoder();

function textChildren(element: XmlElement): XmlText[] {
  const values: XmlText[] = [];

  for (const child of element.children) {
    if (child.kind === 'text') {
      values.push(child);
    }
  }

  return values;
}

function sourceBytes(xml: string): Uint8Array {
  return encoder.encode(xml);
}

describe('XML parser', () => {
  test('tracks UTF-8 byte offsets and decodes multibyte attribute and text values', () => {
    const xml = '<r note="é😀">Aé😀&amp;Z</r>';
    const bytes = sourceBytes(xml);
    const document = parseXml(bytes);
    const attr = document.root.attrs[0];
    const text = textChildren(document.root)[0];
    expect(attr?.value).toBe('é😀');
    expect(attr?.start).toBe(3);
    expect(attr?.end).toBe(16);
    expect(text?.value).toBe('Aé😀&Z');
    expect(text?.start).toBe(17);
    expect(text?.end).toBe(30);
    expect(document.text(text?.start ?? 0, text?.end ?? 0)).toBe('Aé😀&amp;Z');
    expect(bytes.length).toBe(34);
  });

  test('resolves scoped default and prefixed namespaces including the built-in xml prefix', () => {
    const xml = '<root xmlns="urn:outer" xmlns:p="urn:p" xml:space="preserve"><item p:id="1"><inner xmlns="urn:inner"><leaf/></inner><plain xmlns=""/></item></root>';
    const root = parseXml(sourceBytes(xml)).root;
    const item = root.children[0];
    expect(root.ns).toBe('urn:outer');
    expect(root.attr('http://www.w3.org/XML/1998/namespace', 'space')).toBe('preserve');
    expect(item?.kind).toBe('element');

    if (item?.kind !== 'element') {
      throw new Error('Expected item element');
    }

    expect(item.ns).toBe('urn:outer');
    expect(item.attr('urn:p', 'id')).toBe('1');
    const nested = item.children[0];
    expect(nested?.kind === 'element' ? nested.ns : '').toBe('urn:inner');
    const plain = item.children[1];
    expect(plain?.kind === 'element' ? plain.ns : 'not-element').toBe('');
    expect([...descendants(root, 'urn:inner', 'leaf')]).toHaveLength(1);
    expect([...descendants(root, 'urn:outer', 'root')]).toHaveLength(0);
  });

  test('parses self-closing elements, CDATA, comments, processing instructions, and doctype', () => {
    const xml = '<?xml version="1.0"?><!DOCTYPE r [<!ELEMENT r ANY>]><!--before--><r><?p value?><empty/><!--inside--><![CDATA[a<&é]]></r>';
    const root = parseXml(sourceBytes(xml)).root;
    const empty = root.children[0];
    expect(empty?.kind).toBe('element');

    if (empty?.kind !== 'element') {
      throw new Error('Expected self-closing element');
    }

    expect(empty.openEnd).toBe(empty.closeStart);
    expect(empty.closeStart).toBe(empty.end);
    const cdata = textChildren(root)[0];
    expect(cdata?.value).toBe('a<&é');
    expect(cdata?.cdata).toBe(true);
  });

  test('decodes predefined and numeric entities in text and attributes', () => {
    const root = parseXml(sourceBytes('<r a="&amp;&lt;&gt;&apos;&quot;&#65;&#x1f642;">&amp;&lt;&gt;&apos;&quot;&#65;&#x1f642;</r>')).root;
    expect(root.attr('', 'a')).toBe(`&<>'"A🙂`);
    expect(textChildren(root)[0]?.value).toBe(`&<>'"A🙂`);
  });

  test('rejects malformed XML as XML_SYNTAX with byte offset and expected/found details', () => {
    const malformed: readonly (readonly [string, number])[] = [
      ['<a>', 3],
      ['<a></b>', 3],
      ['<a>&bad;</a>', 3],
    ];

    for (const [xml, offset] of malformed) {
      try {
        parseXml(sourceBytes(xml));
        throw new Error('Expected XML parse failure');
      } catch (error) {
        expect(error).toBeInstanceOf(DocxError);

        if (!(error instanceof DocxError)) {
          throw error;
        }

        expect(error.code).toBe('XML_SYNTAX');
        expect(error.message).toContain(`byte ${offset}`);
        expect(error.message).toContain('expected');
        expect(error.message).toContain('found');
      }
    }
  });

  test('parses a synthetic 5 MB document.xml under 300 ms', () => {
    const payload = 'x'.repeat(5 * 1024 * 1024);
    const source = sourceBytes(`<w:document xmlns:w="${NS.w}"><w:body><w:p><w:r><w:t>${payload}</w:t></w:r></w:p></w:body></w:document>`);
    const started = performance.now();
    const document = parseXml(source);
    const elapsed = performance.now() - started;
    let count = 0;

    for (const element of descendants(document.root, NS.w, 't')) {
      count += 1;
      expect(textChildren(element)[0]?.value.length).toBe(payload.length);
    }

    expect(count).toBe(1);
    expect(elapsed).toBeLessThan(300);
  });
});

describe('XML output helpers', () => {
  test('escapes text and attribute metacharacters', () => {
    expect(escapeText('a&<b>')).toBe('a&amp;&lt;b&gt;');
    expect(escapeAttr('a&<b>"\'')).toBe('a&amp;&lt;b&gt;&quot;&apos;');
  });

  test('replaces a text byte range without changing other source bytes', () => {
    const source = sourceBytes('<w:p xmlns:w="urn:w"><w:t>old</w:t><w:r><w:t>keepé</w:t></w:r></w:p>');
    const document = parseXml(source);
    const text = [...descendants(document.root, 'urn:w', 't')][0];

    if (text === undefined) {
      throw new Error('Expected text element');
    }

    const result = applySplices(source, [{ start: text.openEnd, end: text.closeStart, insert: 'new' }]);
    const expected = sourceBytes('<w:p xmlns:w="urn:w"><w:t>new</w:t><w:r><w:t>keepé</w:t></w:r></w:p>');
    expect(result).toEqual(expected);
    expect(source.slice(text.openEnd, text.closeStart).join(',')).toBe(sourceBytes('old').join(','));
  });

  test('rejects overlapping splices and preserves equal-point insertion order', () => {
    const source = sourceBytes('abcd');

    try {
      applySplices(source, [
        { start: 1, end: 3, insert: 'x' },
        { start: 2, end: 2, insert: 'y' },
      ]);
      throw new Error('Expected splice overlap failure');
    } catch (error) {
      expect(error).toBeInstanceOf(DocxError);

      if (!(error instanceof DocxError)) {
        throw error;
      }

      expect(error.code).toBe('SPLICE_OVERLAP');
    }

    expect(applySplices(source, [
      { start: 2, end: 2, insert: 'X' },
      { start: 2, end: 2, insert: encoder.encode('Y') },
    ])).toEqual(sourceBytes('abXYcd'));
  });
});

describe('canonicalXml', () => {
  const canon = (xml: string): string | undefined => canonicalXml(encoder.encode(xml));

  test('ignores namespace prefixes, attribute order, indentation and Word bookkeeping', () => {
    for (let index = 0; index < 8; index += 1) {
      const word = `<w:p xmlns:w="${NS.w}" w:rsidR="${index.toString(16)}" w:b="1" w:i="2">\n  <w:t> x </w:t>\n</w:p>`;
      const other = `<q:p xmlns:q="${NS.w}" q:i="2" q:rsidR="${(index + 99).toString(16)}" q:b="1"><q:t> x </q:t></q:p>`;

      expect(canon(word)).toBe(canon(other));
    }
  });

  test('distinguishes text and attribute value changes', () => {
    expect(canon('<a xmlns="urn:w"><b>one</b></a>')).not.toBe(canon('<a xmlns="urn:w"><b>two</b></a>'));
    expect(canon('<a xmlns="urn:w" k="1"/>')).not.toBe(canon('<a xmlns="urn:w" k="2"/>'));
    expect(canon('not xml <')).toBeUndefined();
  });

  test('does not equate embedded markup, whitespace, or custom IDs with serialization noise', () => {
    const pairs = [
      ['<a x="1 |y=2"/>', '<a x="1" y="2"/>'],
      ['<a>&lt;|b &gt;&lt;/&gt;</a>', '<a><b/></a>'],
      ['<a><b/> <c/></a>', '<a><b/><c/></a>'],
      ['<a paraId="1"/>', '<a paraId="2"/>'],
      [`<w:t xmlns:w="${NS.w}"> </w:t>`, `<w:t xmlns:w="${NS.w}"/>`],
    ] as const;

    for (const [before, after] of pairs) {
      const beforeKey = canon(before);
      const afterKey = canon(after);

      expect(beforeKey).not.toBeUndefined();
      expect(afterKey).not.toBeUndefined();
      expect(beforeKey).not.toBe(afterKey);
    }
  });
});
