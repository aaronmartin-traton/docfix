import { describe, expect, test } from 'bun:test';
import { loadModel, type DocModel } from '../../src/model/index.ts';
import { applyOps } from '../../src/patch/index.ts';
import { DocxPackage } from '../../src/pkg/package.ts';
import type { Op } from '../../src/plan/types.ts';
import { NS, descendants } from '../../src/xml/index.ts';
import { getProfile } from '../../src/profiles/index.ts';
import { verifyPatch } from '../../src/verify/index.ts';
import { buildDocx } from '../support/docx.ts';

const W = NS.w;
const W14 = NS.w14;
const W15 = NS.w15;
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = NS.pkgRel;
const W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const context = { author: 'Patch Author', initials: 'PA', date: '2026-10-26T12:00:00Z', tracked: true } as const;

function document(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}</w:body></w:document>`;
}

function model(bytes: Uint8Array): DocModel {
  return loadModel(DocxPackage.open(bytes));
}

function patch(bytes: Uint8Array, op: Op): Uint8Array {
  return applyOps(model(bytes), [op], context, undefined).bytes;
}

function patchMany(bytes: Uint8Array, ops: readonly Op[]): Uint8Array {
  return applyOps(model(bytes), ops, context, undefined).bytes;
}

function noPartsDocx(): Uint8Array {
  return buildDocx(new Map([
    ['word/document.xml', document('<w:p><w:r><w:t>Start middle end</w:t></w:r></w:p>')],
  ]));
}

describe('comment lifecycle patch operations', () => {
  test('creates comment parts and round-trips add, reply, resolve, reopen, and delete', () => {
    let bytes = noPartsDocx();
    bytes = patch(bytes, { op: 'addComment', loc: 'p0', find: 'middle', text: 'Root note' });

    let target = model(bytes);
    expect(target.comments).toHaveLength(1);
    expect(target.comments[0]).toMatchObject({ author: context.author, initials: context.initials, text: 'Root note', anchorText: 'middle', done: false });

    for (const part of ['word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml', 'word/people.xml']) {
      expect(target.pkg.has(part)).toBe(true);
    }

    for (const type of ['/comments', '/commentsExtended', '/commentsIds', '/commentsExtensible', '/people']) {
      expect(target.pkg.relsOfType(target.pkg.mainPart, type)).toHaveLength(1);
    }

    const parent = target.comments[0];

    if (parent === undefined) throw new Error('The added parent comment is missing');
    bytes = patch(bytes, { op: 'replyComment', comment: parent.id, text: 'Reply note' });
    target = model(bytes);
    expect(target.comments).toHaveLength(2);
    expect(target.comments[1]).toMatchObject({ author: context.author, parentId: parent.id, anchorText: 'middle', done: false });

    bytes = patch(bytes, { op: 'resolveComment', comment: parent.id });
    target = model(bytes);
    expect(target.comments.find((comment) => comment.id === parent.id)?.done).toBe(true);

    bytes = patch(bytes, { op: 'reopenComment', comment: parent.id });
    target = model(bytes);
    expect(target.comments.find((comment) => comment.id === parent.id)?.done).toBe(false);

    bytes = patch(bytes, { op: 'deleteComment', comment: parent.id });
    target = model(bytes);
    expect(target.comments).toEqual([]);
    const mainBytes = target.pkg.bytes(target.pkg.mainPart);
    const mainText = target.pkg.xml(target.pkg.mainPart).text(0, mainBytes.length);
    expect(mainText).not.toContain('commentRangeStart');
    expect(mainText).not.toContain('commentRangeEnd');
    expect(mainText).not.toContain('commentReference');

    for (const part of ['word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml']) {
      expect(Array.from(descendants(target.pkg.xml(part).root, W, 'comment'))).toHaveLength(0);
    }

    expect(Array.from(descendants(target.pkg.xml('word/commentsExtended.xml').root, W15, 'commentEx'))).toHaveLength(0);
    expect(Array.from(descendants(target.pkg.xml('word/commentsIds.xml').root, W16CID, 'commentId'))).toHaveLength(0);
    expect(Array.from(descendants(target.pkg.xml('word/commentsExtensible.xml').root, W16CEX, 'commentExtensible'))).toHaveLength(0);
  });

  test('composes replies, status changes, and duplicate thread deletions in one patch', () => {
    const rootBytes = patch(noPartsDocx(), { op: 'addComment', loc: 'p0', text: 'Root note' });
    const root = model(rootBytes).comments[0];

    if (root === undefined) throw new Error('The root comment is missing');
    const replyBytes = patch(rootBytes, { op: 'replyComment', comment: root.id, text: 'Reply note' });
    const threaded = model(replyBytes);
    const reply = threaded.comments[1];

    if (reply === undefined) throw new Error('The reply comment is missing');

    const replyThenResolve = model(patchMany(rootBytes, [
      { op: 'replyComment', comment: root.id, text: 'Same-patch reply' },
      { op: 'resolveComment', comment: root.id },
    ]));

    expect(replyThenResolve.comments[0]?.done).toBe(true);
    expect(replyThenResolve.comments[1]).toMatchObject({ parentId: root.id, anchorText: 'Start middle end' });

    const resolveThenDelete = patchMany(replyBytes, [
      { op: 'resolveComment', comment: root.id },
      { op: 'deleteComment', comment: root.id },
    ]);

    expect(model(resolveThenDelete).comments).toEqual([]);

    const repeatedThreadResult = applyOps(threaded, [
      { op: 'deleteComment', comment: root.id },
      { op: 'deleteComment', comment: reply.id },
      { op: 'reopenComment', comment: reply.id },
    ], context, undefined);

    expect(model(repeatedThreadResult.bytes).comments).toEqual([]);
    expect(repeatedThreadResult.applied[1]?.touched).toEqual(reply.anchorLoc === undefined ? [] : [reply.anchorLoc]);

    const childThenParentDelete = patchMany(replyBytes, [
      { op: 'deleteComment', comment: reply.id },
      { op: 'deleteComment', comment: root.id },
    ]);

    expect(model(childThenParentDelete).comments).toEqual([]);
  });

  test('updates existing comment parts and anchors a full cell', () => {
    const relationships = `<Relationships xmlns="${PKG_REL}"><Relationship Id="c" Type="${R}/comments" Target="comments.xml"/><Relationship Id="ce" Type="http://schemas.microsoft.com/office/word/2012/wordml/commentsExtended" Target="commentsExtended.xml"/><Relationship Id="ci" Type="http://schemas.microsoft.com/office/word/2016/wordml/commentsIds" Target="commentsIds.xml"/><Relationship Id="cx" Type="http://schemas.microsoft.com/office/word/2018/wordml/commentsExtensible" Target="commentsExtensible.xml"/><Relationship Id="p" Type="http://schemas.microsoft.com/office/word/2012/wordml/people" Target="people.xml"/><Relationship Id="s" Type="${R}/styles" Target="styles.xml"/></Relationships>`;

    const existing = buildDocx(new Map([
      ['word/document.xml', document('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell text</w:t></w:r></w:p><w:p><w:r><w:t>Second line</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')],
      ['word/_rels/document.xml.rels', relationships],
      ['word/comments.xml', `<w:comments xmlns:w="${W}" xmlns:w14="${W14}"></w:comments>`],
      ['word/commentsExtended.xml', `<w15:commentsEx xmlns:w15="${W15}"></w15:commentsEx>`],
      ['word/commentsIds.xml', `<w16cid:commentsIds xmlns:w16cid="${W16CID}"></w16cid:commentsIds>`],
      ['word/commentsExtensible.xml', `<w16cex:commentsExtensible xmlns:w16cex="${W16CEX}"></w16cex:commentsExtensible>`],
      ['word/people.xml', `<w15:people xmlns:w15="${W15}"></w15:people>`],
      ['word/styles.xml', `<w:styles xmlns:w="${W}"><w:style w:type="character" w:styleId="CommentReference"/></w:styles>`],
    ]));

    let bytes = patch(existing, { op: 'addComment', loc: 't0:r0:c0', text: 'Cell note' });
    let target = model(bytes);
    const parent = target.comments[0];

    if (parent === undefined) throw new Error('The added cell comment is missing');
    const mainBytes = target.pkg.bytes(target.pkg.mainPart);
    const mainText = target.pkg.xml(target.pkg.mainPart).text(0, mainBytes.length);

    expect(parent).toMatchObject({ text: 'Cell note', anchorText: 'Cell textSecond line' });
    expect(mainText).toContain('<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>');

    for (const type of ['/comments', '/commentsExtended', '/commentsIds', '/commentsExtensible', '/people']) {
      expect(target.pkg.relsOfType(target.pkg.mainPart, type)).toHaveLength(1);
    }

    bytes = patch(bytes, { op: 'replyComment', comment: parent.id, text: 'Cell reply' });
    target = model(bytes);
    expect(target.comments[1]).toMatchObject({ parentId: parent.id, anchorText: 'Cell textSecond line' });

    bytes = patch(bytes, { op: 'resolveComment', comment: parent.id });
    target = model(bytes);
    expect(target.comments.find((comment) => comment.id === parent.id)?.done).toBe(true);

    bytes = patch(bytes, { op: 'reopenComment', comment: parent.id });
    target = model(bytes);
    expect(target.comments.find((comment) => comment.id === parent.id)?.done).toBe(false);

    bytes = patch(bytes, { op: 'deleteComment', comment: parent.id });
    expect(model(bytes).comments).toEqual([]);
  });

  test('tracks comment and people parts through patch verification', () => {
    const target = model(noPartsDocx());

    const added = applyOps(target, [{ op: 'addComment', loc: 'p0', find: 'middle', text: 'Root note' }], {
      author: 'Root Author',
      initials: 'RA',
      date: context.date,
      tracked: true,
    }, undefined);

    const addedOutput = model(added.bytes);
    const parent = addedOutput.comments[0];

    if (parent === undefined) throw new Error('The added parent comment is missing');

    expect(added.changedParts).toEqual(expect.arrayContaining([
      'word/comments.xml',
      'word/commentsExtended.xml',
      'word/commentsIds.xml',
      'word/commentsExtensible.xml',
      'word/people.xml',
    ]));
    expect(verifyPatch(target, addedOutput, added.applied, true, getProfile('generic'), added.changedParts).status).toBe('PASS');

    const reply = applyOps(addedOutput, [{ op: 'replyComment', comment: parent.id, text: 'Reply note' }], context, undefined);
    const replyOutput = model(reply.bytes);

    expect(reply.changedParts).toEqual(expect.arrayContaining([
      'word/comments.xml',
      'word/commentsExtended.xml',
      'word/commentsIds.xml',
      'word/commentsExtensible.xml',
      'word/people.xml',
    ]));
    expect(verifyPatch(addedOutput, replyOutput, reply.applied, true, getProfile('generic'), reply.changedParts).status).toBe('PASS');
  });
});
