import esbuild from 'esbuild';

await esbuild.build({
  entryPoints: ['electron/main.ts'],
  bundle: true,
  platform: 'node',
  target: 'node20',
  external: ['electron'],
  outfile: 'dist-electron/main.js',
  format: 'cjs',
  logLevel: 'info',
});

await esbuild.build({
  entryPoints: ['electron/preload.ts'],
  bundle: true,
  platform: 'node',
  target: 'node20',
  external: ['electron'],
  outfile: 'dist-electron/preload.js',
  format: 'cjs',
  logLevel: 'info',
});
