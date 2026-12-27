// Compile the standalone executable: dist/docxtool.exe (Bun embeds the runtime).
const out = 'dist/docxtool.exe';
const proc = Bun.spawnSync(['bun', 'build', 'src/main.ts', '--compile', '--bytecode', '--outfile', out]);

if (proc.exitCode !== 0) {
  console.error(proc.stderr.toString());
  process.exit(1);
}

console.log(`built ${out}`);
