import typescript from '@rollup/plugin-typescript';

export default {
  input: { index: 'src/index.ts', node: 'src/node.ts' },
  external: (id) => id === 'exceljs' || id.startsWith('node:'),
  output: [
    { dir: 'dist', format: 'es', sourcemap: true },
    {
      dir: 'dist',
      format: 'cjs',
      entryFileNames: '[name].cjs',
      chunkFileNames: '[name]-[hash].cjs',
      sourcemap: true,
    },
  ],
  plugins: [typescript()],
};
