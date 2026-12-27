// The scenario runner runs as a plain `node eval/luna/run.mjs` subprocess, so
// it cannot reach this session's task tool directly. Instead the harness
// (this session) drives scenarios in-process: each scenario's task is
// dispatched here as an m1 subagent, and grading reads the temp dir after the
// agent finishes. run.mjs stays as the deterministic grader invoked per
// scenario directory.

export function scenarioTask(scenario, outDir) {
  return scenario.task.replaceAll('{OUT}', outDir);
}
