#!/usr/bin/env node
/**
 * Word Web 离线引擎 CLI 兼容入口（直接转发至强类型去混淆 TypeScript 实现 `./ts/cli.ts`）。
 */

import { runCli } from './ts/cli.ts';

runCli(process.argv.slice(2));
