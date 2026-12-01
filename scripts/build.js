import fs from 'node:fs/promises';
import path from 'node:path';
import { build } from 'esbuild';
import { projectRoot, publicRoot, distRoot } from './paths.js';

// Only the project's fixed dist directory may be removed.
if (path.dirname(distRoot) !== path.resolve(projectRoot) || path.basename(distRoot) !== 'dist') {
  throw new Error('构建目录必须是当前项目的 dist 子目录');
}
await fs.rm(distRoot, { recursive: true, force: true });
await fs.cp(publicRoot, distRoot, { recursive: true });
await fs.copyFile(path.join(projectRoot, 'node_modules/@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css'), path.join(distRoot, 'spread.css'));
await build({ entryPoints: [path.join(publicRoot, 'app.js')], bundle: true, format: 'esm', target: 'es2022',
  outfile: path.join(distRoot, 'app.js'), minify: true, sourcemap: false, logLevel: 'info' });
console.log('构建完成：dist/（包含页面与应用代码）');
console.log('运行 npm run preview 启动包含协同和 SQLite 持久化的服务。');
