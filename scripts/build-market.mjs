#!/usr/bin/env node
/**
 * Generate market/index.json (format 1) from package.json and icon.svg so the
 * self-hosted index cannot drift from the released version.
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const root = process.cwd();
const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
const icon = readFileSync(join(root, 'icon.svg')).toString('base64');

const title = { en: 'DOCX restricted editor', zh: 'DOCX 受限编辑器' };
const description = {
  en: 'Edit paragraph and table-cell text of a .docx in the right Sidebar; structural content stays untouched, saves are version-guarded and atomic.',
  zh: '在右侧边栏直接修改 .docx 的段落与表格文字；结构一律不动，保存带版本守卫并原子写回。',
};

const plugin = {
  name: pkg.name,
  title,
  description,
  icon: `data:image/svg+xml;base64,${icon}`,
  author: pkg.author ?? 'dsh-docx-limited-editor contributors',
  homepage: pkg.homepage ?? pkg.repository?.url?.replace(/^git\+/u, '').replace(/\.git$/u, '') ?? '',
  repository: { url: (pkg.repository?.url ?? '').replace(/^git\+/u, '').replace(/\.git$/u, '') },
  metadata: {
    category: 'tools',
    keywords: pkg.keywords ?? [],
    labels: [],
  },
  versions: [
    {
      version: pkg.version,
      source: { type: 'npm' },
      engines: pkg.engines ?? {},
    },
  ],
};

const index = {
  format: 1,
  title,
  description,
  metadata: {
    categories: { tools: { title: { en: 'Tools', zh: '工具' } } },
    labels: {},
    sortKeys: {},
  },
  plugins: [plugin],
};

mkdirSync(join(root, 'market'), { recursive: true });
writeFileSync(join(root, 'market', 'index.json'), `${JSON.stringify(index, null, 2)}\n`, 'utf8');
console.log(`market/index.json written for ${pkg.name}@${pkg.version}`);
