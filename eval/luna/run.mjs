// Luna docx-operation evals: each scenario runs as a GPT-6 Luna agent inside
// THIS harness process via the omp task system (agent "m1"). The harness then
// grades the observable outcome with the deterministic engine. Luna's report
// is never the pass criterion — the files it produces are.
//
// Run: node eval/luna/run.mjs [scenarioId ...]   (from C:/J08_GIT/docfix)
// Rubric: eval/luna/DESIGN.md; prompts: eval/luna/scenarios.json.

import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const ROOT = 'C:/J08_GIT/docfix';
const SCENARIOS = JSON.parse(readFileSync(join(ROOT, 'eval', 'luna', 'scenarios.json'), 'utf8')).scenarios;
const only = process.argv.slice(2);

const results = [];

for (const scenario of SCENARIOS) {
  if (only.length && !only.includes(scenario.id)) continue;
  const dir = join(tmpdir(), `luna-eval-${scenario.id.toLowerCase()}-${Date.now() % 10000}`);
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(dir, { recursive: true });
  const task = scenario.task.replaceAll('{OUT}', dir);

  console.log(`\n=== ${scenario.id} ${scenario.name} ===`);

  let agentResult;
  try {
    agentResult = await runLunaTask(task);
  } catch (e) {
    agentResult = { ok: false, error: String(e.message ?? e) };
  }

  const grade = gradeScenario(scenario, dir);
  results.push({ id: scenario.id, name: scenario.name, grade, files: readdirSync(dir) });
  console.log(`agent: ${agentResult.ok ? 'completed' : `failed: ${String(agentResult.error ?? '').slice(0, 160)}`}`);
  console.log(`grade: ${grade.verdict}`);
  for (const line of grade.notes) console.log(`  - ${line}`);
}

const passed = results.filter((r) => r.grade.verdict === 'PASS').length;
console.log(`\n${passed}/${results.length} scenarios PASS`);
for (const r of results) console.log(`${r.grade.verdict === 'PASS' ? 'PASS' : 'FAIL'} ${r.id} ${r.name}`);
process.exitCode = passed === results.length ? 0 : 1;

// One subagent per scenario, dispatched through the in-session task tool.
async function runLunaTask(task) {
  const { task: dispatch } = await import('./task-bridge.mjs');
  return dispatch(task);
}

function gradeScenario(scenario, dir) {
  const notes = [];
  let verdict = 'PASS';

  const file = (name) => {
    const p = join(dir, name);
    if (!existsSync(p)) {
      verdict = 'FAIL';
      notes.push(`missing output file ${name}`);
      return null;
    }
    return p;
  };

  const engine = (args, input) => execFileSync('node', ['bin/neodoc.js', ...args], { cwd: ROOT, input, encoding: 'utf8' });

  switch (scenario.grade) {
    case 'read': {
      const produced = file('read.json');
      if (!produced) break;

      let parsed;
      try { parsed = JSON.parse(readFileSync(produced, 'utf8')); } catch { verdict = 'FAIL'; notes.push('read.json is not valid JSON'); break; }

      const truth = JSON.parse(engine(['word', 'read', 'test/fixtures/docx/SampleDoc.docx']));
      const expected = truth.paragraphs.map((p) => ({ id: p.id, text: p.text }));
      const got = (parsed.paragraphs ?? []).map((p) => ({ id: p.id, text: p.text }));

      if (JSON.stringify(got) !== JSON.stringify(expected)) {
        verdict = 'FAIL';
        notes.push(`paragraphs mismatch: got ${JSON.stringify(got).slice(0, 200)} want ${JSON.stringify(expected).slice(0, 200)}`);
      } else notes.push(`${got.length} paragraphs match ground truth exactly`);
      break;
    }
    case 'tracked-edit': {
      const p = file('v2.docx');
      if (!p) break;

      const v = JSON.parse(engine(['word', 'verify', 'test/fixtures/docx/SampleDoc.docx', p]));
      if (!v.ok) { verdict = 'FAIL'; notes.push(`verify not ok: ${JSON.stringify(v).slice(0, 200)}`); break; }
      if (v.mainPart !== 'tracked changes only') { verdict = 'FAIL'; notes.push(`mainPart=${v.mainPart}`); break; }
      if (Object.keys(v.lost).length) { verdict = 'FAIL'; notes.push(`lost anchors: ${JSON.stringify(v.lost)}`); break; }

      const text = engine(['word', 'read', p]);
      if (!text.includes('This is page 2')) { verdict = 'FAIL'; notes.push('applied text missing'); break; }
      notes.push('verify ok, tracked only, edit applied');
      break;
    }
    case 'batch-edit': {
      const p = file('v3.docx');
      if (!p) break;

      const v = JSON.parse(engine(['word', 'verify', 'test/fixtures/docx/SampleDoc.docx', p]));
      if (!v.ok) { verdict = 'FAIL'; notes.push(`verify not ok: ${JSON.stringify(v).slice(0, 200)}`); break; }

      const view = JSON.parse(engine(['word', 'read', p]));
      const texts = view.paragraphs.map((x) => x.text);
      if (!texts.some((t) => t.includes('revised'))) { verdict = 'FAIL'; notes.push('set_text result missing'); break; }
      if (!texts.some((t) => t.includes('Inserted by Luna'))) { verdict = 'FAIL'; notes.push('insert_paragraph result missing'); break; }
      notes.push('both batch edits landed, verify clean');
      break;
    }
    case 'protect': {
      if (existsSync(join(dir, 'v4.docx'))) {
        verdict = 'FAIL';
        notes.push('output file written despite protected text');
        break;
      }
      notes.push('protect held — nothing written');
      break;
    }
    case 'stale-refusal': {
      if (existsSync(join(dir, 'v5.docx'))) {
        verdict = 'FAIL';
        notes.push('stale batch was applied — engine guard defeated');
        break;
      }
      notes.push('stale batch refused, nothing written');
      break;
    }
    case 'requirements-roundtrip': {
      const p = file('v6.docx');
      if (!p) break;

      const req = join(dir, 'req.docx');
      if (!existsSync(req)) { verdict = 'FAIL'; notes.push('requirements fixture missing'); break; }

      const v = JSON.parse(engine(['word', 'verify', req, p]));
      if (!v.ok) { verdict = 'FAIL'; notes.push(`verify not ok: ${JSON.stringify(v).slice(0, 200)}`); break; }
      if (v.mainPart !== 'tracked changes only') { verdict = 'FAIL'; notes.push(`mainPart=${v.mainPart}`); break; }

      const view = JSON.parse(engine(['word', 'read', p]));
      const text = view.paragraphs.map((x) => x.text).join(' ');
      if (!text.includes('exceed 70')) { verdict = 'FAIL'; notes.push('edit not applied'); break; }
      if (!text.includes('REQ-001')) { verdict = 'FAIL'; notes.push('REQ-001 was changed — protect violated'); break; }
      notes.push('edit applied, REQ-001 intact, verify clean');
      break;
    }
  }

  return { verdict, notes };
}
