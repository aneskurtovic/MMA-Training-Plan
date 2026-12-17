import {cp, mkdir, rm} from 'node:fs/promises';

const output = new URL('../.sylar-static/', import.meta.url);
await rm(output, {recursive: true, force: true});
await mkdir(new URL('bos/', output), {recursive: true});
const files = ['planner', 'fonts', 'pwa', 'camp.html', 'PLAN-EXCHANGE.md',
  'MMA_Training_Tracker.xlsx', 'overview.md', 'bos/overview.md'];
await Promise.all(files.map(file => cp(new URL('../' + file, import.meta.url), new URL(file, output), {recursive: true})));
