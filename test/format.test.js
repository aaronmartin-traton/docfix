import test from 'node:test';
import assert from 'node:assert/strict';
import { format, formatFragment, normalizePre } from '../src/format.js';
import { lint } from '../src/lint.js';
import { parse } from '../src/parse.js';

/** Canonical text without the embedded stylesheet (keeps expectations readable). */
const fmt = (s) => format(s, { style: 'none' }).text;

/** Body content of a canonical document, as lines. */
function bodyOf(text) {
  const lines = text.split('\n');
  const start = lines.findIndex((l) => l.trim() === '<body>');
  const end = lines.findIndex((l) => l.trim() === '</body>');
  return lines.slice(start + 1, end);
}

test('fmt is idempotent on a messy document', () => {
  const messy = `<!DOCTYPE HTML>
<html>
<head><title>Hi</title>
<meta name="author" content="Ken"><meta name="generator" content="old">
</head>
<body class="x">
<h1>Hi</h1>
<p>Hello   <b>world</b>   !
<ul><li>a<li>b</ul>
<TABLE align="center"><TR><TD align=right>1</TD><TD>2</TD></TR></TABLE>
<pre>code line
    indented line

</pre>
</body>
</html>`;
  const once = fmt(messy);
  assert.equal(fmt(once), once);
});

test('whole-document canonical shape', () => {
  const src = '<!doctype html><html><body><p>a</p><section id="s"><h2>T</h2><p>b</p></section></body></html>';
  assert.equal(fmt(src), `<!doctype html>
<html data-neodoc="1" lang="en">
  <head>
    <meta charset="utf-8">
    <title></title>
    <meta content="neodoc 1.0.0" name="generator">
  </head>
  <body>
    <p>a</p>
    <section id="s">
      <h2>T</h2>
      <p>b</p>
    </section>
  </body>
</html>
`);
});

test('inline spacing survives; block edges and runs do not', () => {
  assert.deepEqual(bodyOf(fmt('<body><p>Hello <strong>x</strong> !</p><p>  spaced   out  </p></body>')), [
    '    <p>Hello <strong>x</strong> !</p>',
    '    <p>spaced out</p>',
  ]);
});

test('two runs of whitespace with nothing between them are one run', () => {
  // SPEC §4.4: a run collapses to one space. Markup that produces no node — a stray
  // end tag, or an empty inline element `normalizeChildren` removes — used to split a
  // run in two, so the model emitted two spaces and collapsed them on the next pass
  // (SPEC §4.7). The rendered text is the same either way; the bytes were not.
  const removed = fmt('<body><img alt="a" src="x.png">\n<mark></mark>\n<ins>word word</ins></body>');
  assert.match(removed, /<img alt="a" src="x\.png"> <ins>word word<\/ins>/);
  assert.equal(fmt(removed), removed);
  // A stray end tag leaves the text on both sides with no node between them.
  const stray = fmt('a\n</pre>\nb');
  assert.match(stray, /<body>a b<\/body>/);
  assert.equal(fmt(stray), stray);
});

test('a loose <body> is normalized like a body inside <html>', () => {
  // The body of a document that arrives without an <html> around it is built from the
  // loose element, not from the walk `normalizeElement` does, so its attributes used to
  // skip `cleanAttrs`: `fmt` kept a `style`/`class`/`on*` the next pass dropped
  // (SPEC §4.6, and §4.7 because the two passes disagreed).
  const out = fmt('<body style="color:red" class="c" onclick="x()" data-x="1"><p>x</p></body>');
  assert.match(out, /<body data-x="1">/, 'an unknown attribute is still content');
  assert.equal(out.includes('color:red'), false);
  assert.equal(out.includes('class="c"'), false);
  assert.equal(fmt(out), out);
  const warnings = format('<body style="color:red">', { style: 'none' }).warnings;
  assert.ok(warnings.some((w) => w === 'body: dropped attribute "style" (presentational or event handler)'),
    'dropping it is reported, like on any other element');
});

test('table cells are one per line; alignment moves to data-align', () => {
  assert.deepEqual(bodyOf(fmt('<body><table><tr><th>a</th><td align="right">2</td></tr></table></body>')), [
    '    <table>',
    '      <tr>',
    '        <th>a</th>',
    '        <td data-align="right">2</td>',
    '      </tr>',
    '    </table>',
  ]);
});

test('pre keeps relative indentation across a round trip', () => {
  const src = '<body><pre data-lang="js">a\n  b\n    c\n</pre></body>';
  const once = fmt(src);
  assert.match(once, /<pre data-lang="js">a\n {4}b\n {6}c<\/pre>/);
  assert.equal(fmt(once), once);
  // pre content is normalized to its minimum indentation, then re-indented by fmt.
  assert.equal(normalizePre(once.match(/<pre[^>]*>([\s\S]*)<\/pre>/)[1]), 'a\nb\n  c');
});

test('forbidden and unknown constructs are kept (never destroyed) and linted', () => {
  const out = fmt('<body><div><script>alert(1)</script><p onclick="x()">hi</p></div></body>');
  assert.match(out, /<div>/);
  assert.match(out, /<script>/);
  assert.match(out, /<p>hi<\/p>/);
  const rules = lint(out).map((f) => f.rule);
  assert.ok(rules.includes('vocab'));
  // The script body must not accumulate a blank line per pass (SPEC §4.7).
  assert.equal(fmt(out), out);
  assert.equal(lint(out).filter((f) => f.rule === 'format').length, 0);
});

test('head content outside the model is kept, never deleted', () => {
  // docs/SPEC.md §4.6: script content passes through untouched, and content we do
  // not understand is still content. Dropping it was a silent `fmt -w` data loss.
  const out = fmt('<!doctype html><html><head><title>t</title><script>var a=1;</script><p>KEPT</p></head>'
    + '<body><p>x</p></body></html>');
  assert.match(out, /<script>\nvar a=1;\n<\/script>/);
  assert.match(out, /<p>KEPT<\/p>/);
});

test('a title outside the head moves into it; other metadata stays put and is reported', () => {
  // A misplaced <title> is the document's name, and a browser relocates it too. The
  // bug this guards: the head got an empty <title> while the real one stayed in the
  // body, so every reader of the file saw no title at all.
  const moved = fmt('<!doctype html><html><head><meta charset="utf-8"></head>'
    + '<body><title>Real</title><p>x</p></body></html>');
  assert.match(moved, /<head>[\s\S]*<title>Real<\/title>[\s\S]*<\/head>/);
  assert.equal(moved.split('<body>')[1].includes('<title>'), false);
  // With a title already in the head, the first one in document order wins, as in a
  // browser: the head's own comes first.
  const both = fmt('<!doctype html><html><head><title>Head</title></head><body><title>Body</title><p>x</p></body></html>');
  assert.match(both, /<title>Head<\/title>/);
  assert.equal(both.includes('<title>Body</title>'), false);

  // style/link/base/meta stay where they are: the editor refuses to load a document
  // containing one, which it could not do if fmt had promoted it into the head.
  const style = '<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>t</title>'
    + '<meta content="neodoc 1.0.0" name="generator"></head><body><style>p{}</style><p>x</p></body></html>';
  const findings = lint(style).filter((f) => f.rule === 'misplaced-head');
  assert.deepEqual(findings.map((f) => f.fixable), [false], 'fmt does not move a body <style>');
  assert.match(fmt(style, { style: 'none' }).split('<body>')[1], /<style>/, 'a body <style> stays in the body');
});

test('image dimensions are kept as written, whatever their unit', () => {
  assert.match(fmt('<p><img src="a.png" alt="b" width="50%" height="12em"></p>'),
    /<img alt="b" height="12em" src="a\.png" width="50%">/);
  assert.match(fmt('<p><img src="a.png" alt="b" width="x"></p>'), /width="x"/, 'even an unreadable value is content');
});

test('a block start tag closes an open paragraph, as a browser would', () => {
  // `<p>a<figcaption>b` used to nest, so the caption ended up inside the paragraph.
  assert.deepEqual(bodyOf(fmt('<body><p>a<figcaption>b</figcaption></p></body>')), [
    '    <p>a</p>',
    '    <figcaption>b</figcaption>',
  ]);
  assert.deepEqual(bodyOf(fmt('<body><p>a<details>b</details></p></body>')), [
    '    <p>a</p>',
    '    <details>b</details>',
  ]);
});

test('a title nested in a block is reported where it is, not called fixable', () => {
  const head = '<head><meta charset="utf-8"><title>T</title><meta content="neodoc 1.0.0" name="generator"></head>';
  const nested = `<!doctype html><html data-neodoc="1" lang="en">${head}<body><section><title>Nested</title><p>x</p></section></body></html>`;
  const findings = lint(nested).filter((f) => f.rule === 'misplaced-head');
  assert.deepEqual(findings.map((f) => f.fixable), [false], 'fmt does not move a nested title');
  // A title that is a direct child of the body *is* moved, so that one stays fixable.
  const direct = `<!doctype html><html data-neodoc="1" lang="en">${head}<body><title>Real</title><p>x</p></body></html>`;
  assert.deepEqual(lint(direct).filter((f) => f.rule === 'misplaced-head').map((f) => f.fixable), [true]);
});

test('an attribute value SPEC §3 fixes as an enum is checked', () => {
  const doc = (body) => `<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>t</title><meta content="neodoc 1.0.0" name="generator"></head><body>${body}</body></html>`;
  const bad = lint(doc('<ul><li data-checked="yes">a</li></ul><table><thead><tr><th>h</th></tr></thead><tbody><tr><td data-align="middle">d</td></tr></tbody></table><aside data-thread="c1" data-state="maybe"><p data-author="a">x</p></aside>'));
  const values = bad.filter((f) => f.rule === 'attr-value');
  assert.equal(values.length, 3, values.map((f) => f.message).join(' | '));
  assert.deepEqual(values.map((f) => f.fixable), [false, false, false], 'fmt does not rewrite a value');
  const good = lint(doc('<ul><li data-checked="true">a</li></ul><p><mark data-c="c1">x</mark></p><aside data-thread="c1" data-state="open" data-note="warn"><p data-author="a">x</p></aside>'));
  assert.deepEqual(good.filter((f) => f.rule === 'attr-value'), []);
});

test('deep nesting is reported, not a crash', () => {
  const deep = (n) => `<!doctype html><html><body>${'<section>'.repeat(n)}<p>x</p>${'</section>'.repeat(n)}</body></html>`;
  // Recursive walkers used to end in "Maximum call stack size exceeded" with exit 2.
  const once = fmt(deep(5000));
  assert.equal(fmt(once), once, 'a capped document is still a fixpoint');
  assert.match(once, />x</, 'the content survives where it was');
  assert.ok(parse(deep(5000)).errors.some((e) => /nesting deeper/.test(e.message)), 'the cap is reported');
  assert.ok((once.match(/<section>/g) || []).length < 600, 'the wrappers past the cap are gone');
  assert.equal(parse(fmt(deep(400))).errors.length, 0, 'anything inside the cap is untouched');
});

test('head placement: content moves to the body, metadata stays, nothing is dropped', () => {
  const doc = (head, body = '<p>y</p>') => `<!doctype html><html data-neodoc="1" lang="en"><head>${head}</head><body>${body}</body></html>`;
  const pre = '<meta charset="utf-8"><title>t</title>';
  // A `<p>` written in the head is content: a browser moves it into the body, and no
  // stylesheet hides the head, so leaving it there would render it above the document.
  const junk = doc(`${pre}<p>junk</p>`);
  assert.match(fmt(junk).split('<body>')[1], /<p>junk<\/p>/);
  assert.deepEqual(lint(junk).filter((f) => f.rule === 'misplaced-body').map((f) => f.fixable), [true]);
  // A `<meta>` with nothing to declare is kept and reported, not deleted.
  const bare = doc(`${pre}<meta http-equiv="content-type" content="text/html; charset=utf-8">`);
  assert.match(fmt(bare).split('</head>')[0], /http-equiv="content-type"/);
  assert.equal(lint(fmt(bare)).filter((f) => f.rule === 'meta-unused').length, 1);
  // A second head is malformed; its children are not thrown away with it.
  const two = '<!doctype html><html data-neodoc="1" lang="en"><head><title>t</title></head>'
    + '<head><meta name="author" content="k"></head><body><p>y</p></body></html>';
  assert.match(fmt(two).split('</head>')[0], /name="author"/);
  assert.equal(fmt(two), fmt(fmt(two)), 'and the result is a fixpoint');
  assert.deepEqual(lint(fmt(two)), []);
});

test('a link that runs in the page showing the document is reported', () => {
  const doc = (body) => `<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>t</title>`
    + `<meta content="neodoc 1.0.0" name="generator"></head><body>${body}</body></html>`;
  const bad = doc('<p><a href="java\tscript:alert(1)">x</a></p><p><img alt="a" src="javascript:1"></p>');
  // The tab inside the scheme is what the HTML parser removes before resolving it.
  assert.equal(lint(bad).filter((f) => f.rule === 'url-scheme').length, 2);
  const fine = doc('<p><a href="https://example.com">x</a></p><p><a href="mailto:a@b.example">m</a></p>'
    + '<p><a href="#anchor">#</a></p><p><img alt="a" src="data:image/png;base64,AAAA"></p>');
  assert.deepEqual(lint(fine).filter((f) => f.rule === 'url-scheme'), [], 'a data: image and ordinary links are fine');
  const dataLink = doc('<p><a href="data:text/html,&lt;script&gt;">x</a></p>');
  assert.equal(lint(dataLink).filter((f) => f.rule === 'url-scheme').length, 1, 'a data: *link* is not');
  // A URL parser does not strip U+00A0, so this one is a relative URL, not javascript:.
  const nbsp = doc('<p><a href="\u00A0javascript:alert(1)">x</a></p>');
  assert.deepEqual(lint(nbsp).filter((f) => f.rule === 'url-scheme'), []);
  // An image never executes a data: source.
  const img = doc('<p><img alt="a" src="data:text/html,&lt;script&gt;"></p>');
  assert.deepEqual(lint(img).filter((f) => f.rule === 'url-scheme'), []);
});

test('a finding fmt cannot repair is not advertised as fixable', () => {
  const doc = '<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>t</title>'
    + '<foo>x</foo></head><body><p>y</p></body></html>';
  const findings = lint(doc).filter((f) => f.rule === 'vocab');
  assert.equal(findings.length, 1);
  assert.equal(findings[0].fixable, false, 'fmt keeps an unknown element (invariant 5)');
  assert.equal(fmt(fmt(doc)), fmt(doc));

  // A `<title>` is relocated only from the body `fmt` canonicalizes. One inside a
  // `<body>` that is itself out of place — kept as written, and reported as
  // `structure` — used to be reported fixable, so `lint` said "run fmt -w" about a
  // finding `fmt` never repaired; the exit code stayed 1 forever (invariant 4).
  const nested = fmt('<b><body><title>T</title></body></b>');
  const titles = lint(nested).filter((f) => f.rule === 'misplaced-head');
  assert.deepEqual(titles.map((f) => f.fixable), [false]);
  assert.deepEqual(lint(nested).filter((f) => f.fixable), [], 'a canonical file has nothing fmt could fix');
  assert.equal(fmt(nested), nested);
  // The shapes `fmt` does relocate from, so this stays a rule and not a blanket
  // "never fixable": the loose body, the document's own body, and a top-level title
  // with no body at all. Each ends up as the head's `<title>`.
  for (const movable of ['<body><title>T</title><p>x</p></body>', '<title>T</title><p>x</p>',
    '<body><p>x</p><title>T</title></body>']) {
    assert.match(fmt(movable), /<head>[\s\S]*<title>T<\/title>[\s\S]*<\/head>/, movable);
    assert.deepEqual(lint(fmt(movable)), [], movable);
  }
  // A title the head already has wins, and the body's duplicate is dropped with a
  // warning; the finding still has to disappear after `fmt`.
  const duplicate = '<head><title>h</title></head><body><title>T</title><p>x</p></body>';
  assert.match(fmt(duplicate), /<head>[\s\S]*<title>h<\/title>[\s\S]*<\/head>/);
  assert.deepEqual(lint(fmt(duplicate)).filter((f) => f.rule === 'misplaced-head'), []);
});

test('a comment between two text runs stays inline', () => {
  // On its own line the renderer shows a space the file does not have.
  assert.deepEqual(bodyOf(fmt('<body><p>foo<!--x-->bar</p></body>')), ['    <p>foo<!--x-->bar</p>']);
  assert.deepEqual(bodyOf(fmt('<body><ul><li>a<!--c-->b</li></ul></body>')), [
    '    <ul>',
    '      <li>a<!--c-->b</li>',
    '    </ul>',
  ]);
  // Between two blocks it is a line of its own.
  assert.deepEqual(bodyOf(fmt('<body><p>x</p><!--c--><p>y</p></body>')), [
    '    <p>x</p>',
    '    <!--c-->',
    '    <p>y</p>',
  ]);
});

test('unknown attributes are kept, behaviour and presentation are dropped', () => {
  // docs/SPEC.md §4.6: content we do not understand is still content, so an
  // unknown attribute survives `fmt` (and `lint` reports it, unfixable). An event
  // handler is code and a presentational attribute is what makes Word HTML
  // unmaintainable, so both are dropped with a warning.
  assert.deepEqual(bodyOf(fmt('<body><p foo="bar" data-x="1">x</p></body>')), ['    <p data-x="1" foo="bar">x</p>']);
  assert.deepEqual(bodyOf(fmt('<body><p onclick="x()" onmouseover="y()">hi</p></body>')), ['    <p>hi</p>']);
  assert.deepEqual(bodyOf(fmt('<body><p style="color:red" class="c">hi</p></body>')), ['    <p>hi</p>']);
  const doc = fmt('<!doctype html><html><head><title>t</title></head><body><p foo="bar">x</p></body></html>');
  assert.deepEqual(lint(doc).map((f) => `${f.rule}:${f.fixable}`), ['attr:false'],
    'a kept attribute must not be reported as fixable (invariant 4)');
  // A dropped one is fixed by fmt, so that finding *is* fixable — and one fmt pass
  // leaves nothing to report.
  const raw = '<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>t</title>'
    + '</head><body><p onclick="x()">x</p></body></html>';
  assert.deepEqual(lint(raw).filter((f) => f.rule === 'attr').map((f) => f.fixable), [true]);
  assert.deepEqual(lint(fmt(raw)), []);
});

test('a stray equals sign is skipped, not turned into an attribute', () => {
  // Both shapes come from real converters; only one of them names an attribute.
  assert.deepEqual(bodyOf(fmt('<body><p id="a"=data-x="1">x</p></body>')), ['    <p data-x="1" id="a">x</p>']);
  assert.deepEqual(bodyOf(fmt('<body><p id="a"=junk>x</p></body>')), ['    <p id="a">x</p>']);
});

test('lint reports a non-canonical file as fixable, and clean after fmt', () => {
  assert.equal(lint(fmt('<body><p>hi</p></body>')).length, 0);
  const findings = lint('<p>hi</p>');
  assert.equal(findings.filter((f) => f.rule === 'format').length, 1);
  assert.equal(findings.find((f) => f.rule === 'format').fixable, true);
});

test('lint flags a comment anchor with no thread and a missing alt', () => {
  const rules = lint(fmt('<body><p>a <mark data-c="c1">b</mark></p><p><img src="x.png"></p></body>')).map((f) => f.rule);
  assert.ok(rules.includes('comment-anchor'));
});

test('fragments canonicalize to depth-0 lines', () => {
  const { lines } = formatFragment('<p>hi</p><ul><li>a</li></ul>');
  assert.deepEqual(lines, ['<p>hi</p>', '<ul>', '  <li>a</li>', '</ul>']);
});

test('empty inline elements are dropped, nested ones merged', () => {
  assert.deepEqual(bodyOf(fmt('<body><p><em></em>a<em><em>b</em></em></p></body>')), ['    <p>a<em>b</em></p>']);
});

test('pre whitespace-only lines survive as-is', () => {
  const out = fmt('<body><pre>a\n   \nb</pre></body>');
  assert.equal(fmt(out), out);
  assert.match(out, /a\n {4} {3}\n {4}b/);
});

test('comment threads and tracked changes round-trip', () => {
  const src = `<body>
<p>Claim <mark data-c="c1">x</mark> and <ins data-author="ada" data-at="2026-10-16T09:12:00Z">y</ins><del data-author="ada">z</del>.</p>
<aside data-state="open" data-thread="c1">
<p data-author="ada" data-at="2026-10-16T09:12:00Z">Source?</p>
</aside>
</body>`;
  const out = fmt(src);
  assert.equal(fmt(out), out);
  assert.equal(lint(out).length, 0);
});

test('a nested <head> does not invert the head findings', () => {
  const doc = '<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8"><title>T</title>'
    + '<head><p>inner</p></head></head><body><p>x</p></body></html>';
  const rules = lint(doc).map((f) => `${f.rule}${f.fixable ? '*' : ''}`);
  assert.ok(!rules.includes('misplaced-head'), `the document's own head children are fine, got ${rules}`);
  assert.ok(!rules.includes('misplaced-body*'), `the nested head's <p> is not a fixable promise, got ${rules}`);
  assert.ok(rules.includes('structure'), `a nested <head> is reported, got ${rules}`);
  // `lint --fix` must not report the same fixable finding again.
  const fixed = lint(fmt(doc)).filter((f) => f.fixable).map((f) => f.rule);
  assert.deepEqual(fixed, []);
});

test('head content moves to the front of the body, and head comments are kept', () => {
  const doc = (head, body) => `<!doctype html><html data-neodoc="1" lang="en"><head>${head}</head><body>${body}</body></html>`;
  const moved = fmt(doc('<meta charset="utf-8"><title>T</title><h1>HEAD-H1</h1>', '<p>BODY-P</p>'));
  assert.deepEqual(bodyOf(moved), ['    <h1>HEAD-H1</h1>', '    <p>BODY-P</p>'], 'a browser reads the head content first');
  const kept = fmt(doc('<meta charset="utf-8"><title>T</title><!--KEEP-ME-->'));
  assert.match(kept.split('</head>')[0], /<!--KEEP-ME-->/, 'a comment in the head is content');
  assert.equal(fmt(kept), kept);
});

test('the nesting cap is reported once, not once per tag', () => {
  const deep = `<!doctype html><html><body>${'<section>'.repeat(5000)}<p>x</p>${'</section>'.repeat(5000)}</body></html>`;
  assert.equal(parse(deep).errors.filter((e) => /nesting deeper/.test(e.message)).length, 1);
});

test('a title inside a nested head still names the document', () => {
  const doc = '<!doctype html><html data-neodoc="1" lang="en"><head><meta charset="utf-8">'
    + '<head><title>ONLY</title></head><meta content="neodoc 1.0.0" name="generator"></head><body><p>x</p></body></html>';
  const out = fmt(doc);
  assert.equal((out.match(/<title>[^<]*<\/title>/g) || []).length, 1, `exactly one title, got ${out.match(/<title>[^<]*<\/title>/g)}`);
  assert.match(out, /<title>ONLY<\/title>/, 'a browser parsing the original uses that name');
  assert.equal(fmt(out), out);
});

test('prose that looks like a tag is not a tag (HTML5 tag-open state)', () => {
  // `<2` in prose used to become a `<2 and="">` element, destroying the text and
  // growing the file on every pass; it is escaped text now, and it converges.
  assert.deepEqual(bodyOf(fmt('<p>1<2 and 3>2</p>')), ['    <p>1&lt;2 and 3&gt;2</p>']);
  assert.equal(fmt(fmt('<p>1<2 and 3>2</p>')), fmt('<p>1<2 and 3>2</p>'));
});

test('abruptly closed comments do not swallow the rest of the document', () => {
  assert.deepEqual(bodyOf(fmt('<p>a<!-->b</p><p>c</p>')), ['    <p>a<!---->b</p>', '    <p>c</p>']);
  assert.deepEqual(bodyOf(fmt('<p>x<!--y--!>z</p>')), ['    <p>x<!--y-->z</p>']);
});

test('a comment inside inline flow keeps the spaces around it', () => {
  assert.deepEqual(bodyOf(fmt('<p>a <!--c--> b</p>')), ['    <p>a <!--c--> b</p>']);
  assert.deepEqual(bodyOf(fmt('<ul><li>a <!--c--> b</li></ul>')), [
    '    <ul>',
    '      <li>a <!--c--> b</li>',
    '    </ul>',
  ]);
});

test('a legacy reference in a URL is not decoded (HTML5 attribute rule)', () => {
  assert.match(fmt('<a href="https://x.example/?a=1&not=2&copy=2024">q</a>'),
    /href="https:\/\/x\.example\/\?a=1&amp;not=2&amp;copy=2024"/);
});

test('C1 numeric references become their Windows-1252 characters', () => {
  assert.deepEqual(bodyOf(fmt('<p>&#151;dash&#128;euro</p>')), ['    <p>—dash€euro</p>']);
});

test('script text is passed through untouched, entities and all', () => {
  assert.match(fmt('<script>if (a &amp;&amp; b) {}</script>'), /if \(a &amp;&amp; b\) \{\}/);
});

test('a duplicate attribute keeps its first value; a stray self-closing slash closes nothing', () => {
  assert.match(fmt('<p ID="a" id="b">dup</p>'), /<p id="a">dup<\/p>/);
  const out = fmt('<section/>tail');
  assert.match(out, /<section>/);
  assert.ok(out.indexOf('tail') > out.indexOf('<section>'), 'tail stays inside the section');
  assert.ok(out.indexOf('tail') < out.indexOf('</section>'), 'tail stays inside the section');
});

test('an unterminated attribute value is reported by lint, not silently eaten', () => {
  const findings = lint('<p title="oops\n<p>kept text');
  assert.ok(findings.some((f) => f.rule === 'parse' && /unterminated attribute/.test(f.message)),
    JSON.stringify(findings));
});

test('a space inside an inline element is a word gap, not layout', () => {
  // Word splits "subtle emphasis followed" into runs; the two-space run between
  // them is content. Trimming it at an inline element's edge joined the words.
  assert.deepEqual(bodyOf(fmt('<p>a<em> </em>b</p>')), ['    <p>a<em> </em>b</p>']);
  assert.deepEqual(bodyOf(fmt('<p>a<strong> </strong>b</p>')), ['    <p>a<strong> </strong>b</p>']);
  const once = fmt('<p>a<em> </em>b</p>');
  assert.equal(fmt(once), once);
});
