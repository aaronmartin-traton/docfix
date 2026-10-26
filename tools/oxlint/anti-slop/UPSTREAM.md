# anti-slop vendored plugin provenance

- Source repository: https://github.com/dmmulroy/anti-slop
- Source commit: 13909c9e07590f5a85d93c62712259fe14a883f7 (main, 2026-10)
- Installed by: `~/.omp/agent/skills/install-anti-slop/scripts/install.mjs`
- Installed path: `tools/oxlint/anti-slop/` (entry `index.ts`; `effect/` plugin
  vendored but NOT registered — no direct `effect` dependency in this repo)
- Dependencies: `oxlint` 1.89.0 and `@oxlint/plugins` 1.89.0, exact-pinned dev
  dependencies (matching versions per install procedure)
- Configuration: `.oxlintrc.json` (`jsPlugins` + all generic rules at `error`,
  `oxc/no-accumulating-spread` companion rule enabled)
- Deviations: none from upstream assets; `tools/**` excluded from `tsc` so the
  vendored rule sources (which import `oxlint/plugins-dev`) do not break the
  project typecheck; `dist/**` added to lint ignores
