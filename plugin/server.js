// Agent tool server for lossless Word editing (docs/WORD-EDITING.md,
// local://doclang-adaptation-design.md). Line-delimited JSON-RPC over stdio:
// one request per line, one response per line. Tools:
//
//   read FILE                          → word read (paragraph view with ids)
//   project FILE                       → DocLang projection + revision
//   edit FILE REQUEST -o OUT [--protect REGEX]...  → lossless edit batch
//   verify BEFORE AFTER                → word verify verdict
//
// The host owns author, mode and protect: they arrive as CLI flags and are
// merged over whatever the request carries, so the agent cannot weaken them.
// No file is ever overwritten: edit refuses when OUT exists.

import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { toDoclang } from '../src/doclang.js';

const VERSION = '0.1.0';

const HELP = {
  name: 'neodoc-word',
  version: VERSION,
  tools: {
    read: { args: ['FILE'], description: 'paragraph view of a .docx (ids, styles, locks)' },
    project: { args: ['FILE'], description: 'DocLang projection: XML with thread ids + revision' },
    edit: { args: ['FILE', 'REQUEST', '-o OUT'], options: ['--protect REGEX (repeatable)'], description: 'apply a lossless edit batch to a new file' },
    verify: { args: ['BEFORE', 'AFTER'], description: 'what a tool changed or lost' },
  },
};

function cli(args, input) {
  return execFileSync(process.execPath, ['bin/neodoc.js', ...args], {
    input,
    encoding: 'utf8',
    maxBuffer: 256 * 1024 * 1024,
  });
}

async function handle({ tool, file, request, out, protect }) {
  if (tool === 'read') return { ok: true, result: JSON.parse(cli(['word', 'read', file])) };
  if (tool === 'project') {
    const bytes = new Uint8Array(readFileSync(file));
    const { xml, revision, warnings } = await toDoclang(bytes);
    return { ok: true, result: { xml, revision, warnings } };
  }
  if (tool === 'verify') {
    if (!existsSync(request.after)) return { ok: false, error: { code: 'bad_request', message: `${request.after} does not exist` } };
    try {
      const report = JSON.parse(cli(['word', 'verify', file, request.after]));
      return { ok: report.ok, result: report };
    } catch (e) {
      return { ok: false, error: { code: 'unverifiable', message: String(e.stderr || e.message) } };
    }
  }
  if (tool === 'edit') {
    if (!out) return { ok: false, error: { code: 'bad_request', message: 'edit needs "out"' } };
    if (existsSync(out)) return { ok: false, error: { code: 'exists', message: `${out} already exists; the source is never overwritten` } };
    const flags = ['word', 'edit', file, '-', '-o', out];
    for (const pattern of protect ?? []) flags.push('--protect', pattern);
    try {
      const report = JSON.parse(cli(flags, JSON.stringify(request)));
      return { ok: report.ok, result: report, out };
    } catch (e) {
      return { ok: false, error: { code: 'refused', message: String(e.stdout ?? e.message) } };
    }
  }
  return { ok: false, error: { code: 'bad_tool', message: `unknown tool "${tool}"` } };
}

let buffer = '';
for await (const chunk of process.stdin) {
  buffer += String(chunk);
  let index;
  while ((index = buffer.indexOf('\n')) >= 0) {
    const line = buffer.slice(0, index);
    buffer = buffer.slice(index + 1);
    if (!line.trim()) continue;
    let response;
    try {
      const call = JSON.parse(line);
      response = call.tool === 'help' ? { ok: true, result: HELP } : await handle(call);
    } catch (e) {
      response = { ok: false, error: { code: 'bad_json', message: String(e.message ?? e) } };
    }
    process.stdout.write(`${JSON.stringify(response)}\n`);
  }
}
