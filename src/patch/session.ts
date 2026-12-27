import { DocxError } from '../errors.ts';
import type { DocModel } from '../model/types.ts';
import { formatOps } from '../plan/format.ts';
import type { Op } from '../plan/types.ts';
import { writeZip } from '../pkg/zip.ts';
import { NS, applySplices, escapeAttr, parseXml, type Splice, type XmlElement } from '../xml/index.ts';

interface OwnedSplice {
  readonly splice: Splice;
  readonly opIndex: number;
  readonly opName: string;
  readonly order: number;
}

interface PatchCommit {
  readonly bytes: Uint8Array;
  readonly changedParts: readonly string[];
}


function relationshipPart(source: string): string {
  const separator = source.lastIndexOf('/');
  const directory = separator < 0 ? '' : source.slice(0, separator + 1);
  const name = separator < 0 ? source : source.slice(separator + 1);

  return `${directory}_rels/${name}.rels`;
}

function visitElements(root: XmlElement, visit: (element: XmlElement) => void): void {
  const pending = [root];

  while (pending.length > 0) {
    const element = pending.pop();

    if (element === undefined) continue;
    visit(element);

    for (const child of element.children) {
      if (child.kind === 'element') pending.push(child);
    }
  }
}

function operationLabel(name: string, index: number): string {
  return `${name} (op ${index + 1})`;
}

function overlaps(left: Splice, right: Splice): boolean {
  if (left.start === left.end && right.start === right.end) return false;

  if (left.start === left.end) return left.start >= right.start && left.start < right.end;

  if (right.start === right.end) return right.start >= left.start && right.start < left.end;

  return left.start < right.end && right.start < left.end;
}

export class PatchSession {
  readonly target: DocModel;
  readonly pkg: DocModel['pkg'];
  private readonly splices = new Map<string, OwnedSplice[]>();
  private readonly partChanges = new Map<string, Uint8Array | null>();
  private readonly relationshipIds = new Map<string, Set<number>>();
  private readonly annotationIds = new Set<number>();
  private readonly bookmarkIds = new Set<number>();
  private readonly w14Ids = new Set<string>();
  private readonly deletedCommentIds = new Set<string>();
  private readonly overrides = new Set<string>();
  private readonly defaults = new Set<string>();
  private readonly numIds = new Set<number>();
  private readonly abstractNumIds = new Set<number>();
  private nextNumId = 0;
  private nextAbstractNumId = 0;
  private nextAnnotation = 0;
  private nextBookmark = 0;
  private sequence = 0;
  private hexIdSeed: string | undefined;
  private nextHexId = 0;

  constructor(target: DocModel, private readonly ops: readonly Op[] = []) {
    this.target = target;
    this.pkg = target.pkg;
    this.scanIds();
  }
  addPart(part: string, bytes: Uint8Array): void {
    if (this.pkg.has(part) || this.partChanges.has(part)) {
      throw new DocxError('USAGE', `Cannot add package part ${part}: the part already exists or is staged`);
    }

    this.partChanges.set(part, bytes);
  }

  partBytes(part: string): Uint8Array {
    const staged = this.partChanges.get(part);

    if (staged === null) throw new DocxError('USAGE', `Package part ${part} has been removed in this patch`);

    if (staged instanceof Uint8Array) return staged;

    return this.pkg.bytes(part);
  }
  hasDeletedCommentId(rawId: string): boolean {
    return this.deletedCommentIds.has(rawId);
  }

  markDeletedCommentId(rawId: string): void {
    this.deletedCommentIds.add(rawId);
  }

  hasRootNamespace(part: string, prefix: string, namespace: string): boolean {
    const declaration = parseXml(this.partBytes(part)).root.attrs.find((attribute) => attribute.name === `xmlns:${prefix}`);

    return declaration?.value === namespace;
  }

  requireWordNamespace(part: string): void {
    if (this.hasRootNamespace(part, 'w', NS.w)) return;
    throw new DocxError('USAGE', `Cannot patch ${part}: its root must declare xmlns:w="${NS.w}" because patch XML uses the w prefix`);
  }
  insertXml(part: string, insertion: string, opIndex: number, opName: string): void {
    const staged = this.partChanges.get(part);

    if (staged === null) throw new DocxError('USAGE', `Cannot insert XML into removed package part ${part}`);
    const source = staged instanceof Uint8Array ? staged : this.pkg.bytes(part);
    const document = parseXml(source);
    const splice: Splice = { start: document.root.closeStart, end: document.root.closeStart, insert: insertion };

    if (staged instanceof Uint8Array) this.replacePart(part, applySplices(source, [splice]));
    else this.addSplices(part, [splice], opIndex, opName);
  }

  addSplices(part: string, additions: readonly Splice[], opIndex: number, opName: string): void {
    if (additions.length === 0) return;
    let owned = this.splices.get(part);

    if (owned === undefined) {
      owned = [];
      this.splices.set(part, owned);
    }

    for (const splice of additions) {
      for (const existing of owned) {
        if (existing.opIndex !== opIndex && overlaps(splice, existing.splice)) {
          throw new DocxError(
            'PATCH_CONFLICT',
            `Operations ${operationLabel(existing.opName, existing.opIndex)} and ${operationLabel(opName, opIndex)} overlap in ${part} at [${splice.start}, ${splice.end}) and [${existing.splice.start}, ${existing.splice.end})`,
          );
        }
      }

      owned.push({ splice, opIndex, opName, order: this.sequence });
      this.sequence += 1;
    }
  }

  replacePart(part: string, bytes: Uint8Array): void {
    this.partChanges.set(part, bytes);
    this.splices.delete(part);
  }

  removePart(part: string): void {
    this.partChanges.set(part, null);
    this.splices.delete(part);
  }

  allocateAnnotationId(): number {
    while (this.annotationIds.has(this.nextAnnotation)) this.nextAnnotation += 1;
    const id = this.nextAnnotation;
    this.annotationIds.add(id);
    this.nextAnnotation += 1;

    return id;
  }

  allocateBookmarkId(): number {
    while (this.bookmarkIds.has(this.nextBookmark)) this.nextBookmark += 1;
    const id = this.nextBookmark;
    this.bookmarkIds.add(id);
    this.nextBookmark += 1;

    return id;
  }
  allocateNumId(): number {
    while (this.numIds.has(this.nextNumId)) this.nextNumId += 1;
    const id = this.nextNumId;
    this.numIds.add(id);
    this.nextNumId += 1;

    return id;
  }

  allocateAbstractNumId(): number {
    while (this.abstractNumIds.has(this.nextAbstractNumId)) this.nextAbstractNumId += 1;
    const id = this.nextAbstractNumId;
    this.abstractNumIds.add(id);
    this.nextAbstractNumId += 1;

    return id;
  }

  allocateParaId(): string {
    return this.allocateHexId();
  }

  allocateTextId(): string {
    return this.allocateHexId();
  }

  addRelationship(
    source: string,
    type: string,
    target: string,
    external = false,
    opIndex = 0,
    opName = 'relationship update',
  ): string {
    const relsPart = relationshipPart(source);
    let used = this.relationshipIds.get(source);

    if (used === undefined) {
      used = new Set<number>();

      if (this.pkg.has(relsPart)) {
        for (const relationship of this.pkg.rels(source)) {
          const match = /^rId(\d+)$/u.exec(relationship.id);
          const value = match?.[1];

          if (value !== undefined) used.add(Number(value));
        }
      }

      this.relationshipIds.set(source, used);
    }

    let id = 1;

    while (used.has(id)) id += 1;
    used.add(id);
    const relId = `rId${id}`;
    const targetMode = external ? ' TargetMode="External"' : '';
    const xml = `<Relationship Id="${relId}" Type="${escapeAttr(type)}" Target="${escapeAttr(target)}"${targetMode}/>`;
    const staged = this.partChanges.get(relsPart);

    if (this.pkg.has(relsPart) || staged instanceof Uint8Array) this.insertXml(relsPart, xml, opIndex, opName);
    else {
      const document = `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${NS.pkgRel}">${xml}</Relationships>`;
      this.addPart(relsPart, new TextEncoder().encode(document));
    }

    return relId;
  }

  addOverride(part: string, contentType: string, opIndex = 0, opName = 'content-type override'): void {
    const partName = part.startsWith('/') ? part : `/${part}`;
    const key = partName.toLowerCase();

    if (this.overrides.has(key)) return;
    const document = parseXml(this.partBytes('[Content_Types].xml'));

    for (const child of document.root.children) {
      if (child.kind !== 'element' || child.ns !== NS.ct || child.local !== 'Override') continue;

      if (child.attr('', 'PartName')?.toLowerCase() !== key) continue;
      this.overrides.add(key);

      return;
    }

    this.overrides.add(key);
    const xml = `<Override PartName="${escapeAttr(partName)}" ContentType="${escapeAttr(contentType)}"/>`;
    this.insertXml('[Content_Types].xml', xml, opIndex, opName);
  }

  addDefault(extension: string, contentType: string, opIndex = 0, opName = 'content-type default'): void {
    const key = extension.toLowerCase();

    if (this.defaults.has(key)) return;
    const document = parseXml(this.partBytes('[Content_Types].xml'));

    for (const child of document.root.children) {
      if (child.kind !== 'element' || child.ns !== NS.ct || child.local !== 'Default') continue;

      if (child.attr('', 'Extension')?.toLowerCase() !== key) continue;
      this.defaults.add(key);

      return;
    }

    this.defaults.add(key);
    const xml = `<Default Extension="${escapeAttr(extension)}" ContentType="${escapeAttr(contentType)}"/>`;
    this.insertXml('[Content_Types].xml', xml, opIndex, opName);
  }

  commit(): PatchCommit {
    const changes = new Map(this.partChanges);

    for (const [part, owned] of this.splices) {
      if (changes.has(part)) continue;

      const ordered = owned.slice().sort((left, right) => left.splice.start - right.splice.start
        || left.splice.end - right.splice.end || left.order - right.order);

      changes.set(part, applySplices(this.pkg.bytes(part), ordered.map((item) => item.splice)));
    }

    return { bytes: writeZip(this.pkg.zip, changes), changedParts: Array.from(changes.keys()) };
  }


  private allocateHexId(): string {
    // Replay the same generated identifiers without reusing IDs already in the document.
    this.hexIdSeed ??= new Bun.CryptoHasher('sha256')
      .update(this.pkg.sha256(this.pkg.mainPart))
      .update(formatOps(this.ops))
      .digest('hex');

    for (;;) {
      const sample = new Bun.CryptoHasher('sha256').update(this.hexIdSeed).update(String(this.nextHexId)).digest();
      const value = sample.readUInt32LE(0) & 0x7fffffff;
      this.nextHexId += 1;

      if (value === 0) continue;
      const id = value.toString(16).padStart(8, '0');

      if (!this.w14Ids.has(id)) {
        this.w14Ids.add(id);

        return id;
      }
    }
  }

  private scanIds(): void {
    let maxAnnotation = -1;
    let maxBookmark = -1;
    let maxNumId = -1;
    let maxAbstractNumId = -1;

    for (const part of this.pkg.partNames) {
      if (!part.toLowerCase().endsWith('.xml') && !part.toLowerCase().endsWith('.rels')) continue;
      const document = this.pkg.xml(part);

      visitElements(document.root, (element) => {
        const id = element.attr(NS.w, 'id');

        if (id !== undefined && /^\d+$/u.test(id)) {
          const value = Number(id);

          if (element.ns === NS.w && (element.local === 'bookmarkStart' || element.local === 'bookmarkEnd')) {
            this.bookmarkIds.add(value);
            maxBookmark = Math.max(maxBookmark, value);
          } else {
            this.annotationIds.add(value);
            maxAnnotation = Math.max(maxAnnotation, value);
          }
        }

        const numId = element.ns === NS.w && element.local === 'num'
          ? element.attr(NS.w, 'numId')
          : element.ns === NS.w && element.local === 'numId'
            ? element.attr(NS.w, 'val')
            : undefined;

        const abstractNumId = element.ns === NS.w && element.local === 'abstractNum'
          ? element.attr(NS.w, 'abstractNumId')
          : element.ns === NS.w && element.local === 'abstractNumId'
            ? element.attr(NS.w, 'val')
            : undefined;

        if (numId !== undefined && /^\d+$/u.test(numId)) {
          const value = Number(numId);
          this.numIds.add(value);
          maxNumId = Math.max(maxNumId, value);
        }

        if (abstractNumId !== undefined && /^\d+$/u.test(abstractNumId)) {
          const value = Number(abstractNumId);
          this.abstractNumIds.add(value);
          maxAbstractNumId = Math.max(maxAbstractNumId, value);
        }

        const paraId = element.attr(NS.w14, 'paraId');
        const textId = element.attr(NS.w14, 'textId');

        if (paraId !== undefined) this.w14Ids.add(paraId.toLowerCase());

        if (textId !== undefined) this.w14Ids.add(textId.toLowerCase());
      });
    }

    this.nextAnnotation = maxAnnotation + 1;
    this.nextBookmark = maxBookmark + 1;
    this.nextNumId = Math.max(1, maxNumId + 1);
    this.nextAbstractNumId = Math.max(1, maxAbstractNumId + 1);
  }
}
