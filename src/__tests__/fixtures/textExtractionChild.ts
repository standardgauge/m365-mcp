/**
 * The text extraction child process, compiled for tests.
 *
 * In production the server spawns dist/services/textExtraction/child.js. Under
 * Jest the sources are TypeScript, and the child runs as a real `node` process
 * outside Jest's module system (it has to: pdf.js is an ES module loaded through
 * Node's own require), so the child's directory is transpiled once into a temp
 * directory and the tests point extractText at it.
 */
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ts from 'typescript';

let compiled: string | undefined;

/** Path of the compiled child entry point. */
export function textExtractionChildScript(): string {
  if (compiled) return compiled;
  const src = join(__dirname, '..', '..', 'services', 'textExtraction');
  const out = join(tmpdir(), `m365-text-extraction-${process.pid}`);
  mkdirSync(out, { recursive: true });
  for (const file of readdirSync(src)) {
    if (!file.endsWith('.ts')) continue;
    const { outputText } = ts.transpileModule(readFileSync(join(src, file), 'utf8'), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true },
    });
    writeFileSync(join(out, file.replace(/\.ts$/, '.js')), outputText);
  }
  compiled = join(out, 'child.js');
  return compiled;
}
