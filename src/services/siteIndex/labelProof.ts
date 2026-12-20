/**
 * Proof that label support is on, before a shared site is read while any
 * label is blocked.
 *
 * SharePoint and OneDrive label support is a tenant setting, and PDF label
 * support is a second one. With either off, Graph answers the label call for a
 * file of that kind with success and no labels, exactly as for an unlabelled
 * file. A label that was published recently answers the same way for hours,
 * and a file stored before that keeps answering it. So an empty answer is
 * never proof of anything, and the sync copy proves support instead: it reads
 * a known label back from a Word file and a PDF in a chosen site, each stored
 * at least a day after that label was published. An empty answer for either
 * fails the proof.
 *
 * The proof doesn't replace reading the label inside each file. The batch read
 * still refuses on either (index-batch.md); this proves the half Graph answers
 * is switched on at all.
 */

import { encodeGraphId } from '../opaqueId.js';
import { LABEL_SETTLE_MS, SiteRefused, type LabelProofSettings } from './config.js';
import type { GraphLike } from './siteGraph.js';

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Json = any;

async function proveOne(graph: GraphLike, proof: LabelProofSettings, itemId: string, kind: 'Word' | 'PDF'): Promise<string | null> {
  const path = `/drives/${encodeGraphId(proof.driveId, 'driveId')}/items/${encodeGraphId(itemId, 'itemId')}`;
  let meta: Json;
  try {
    meta = await graph.api(path).select('id,name,file,createdDateTime').get();
  } catch (err) {
    return `the ${kind} proof file could not be read (${(err as { statusCode?: number })?.statusCode ?? 'error'})`;
  }
  const name = typeof meta?.name === 'string' ? meta.name.toLowerCase() : '';
  const want = kind === 'Word' ? '.docx' : '.pdf';
  if (!meta?.file || !name.endsWith(want)) return `the ${kind} proof file is not a ${want} file`;
  const created = Date.parse(meta?.createdDateTime ?? '');
  if (!Number.isFinite(created) || created < proof.publishedAtMs + LABEL_SETTLE_MS) {
    return `the ${kind} proof file was stored less than a day after the label was published`;
  }
  let res: Json;
  try {
    res = await graph.api(`${path}/extractSensitivityLabels`).post(undefined);
  } catch (err) {
    return `Graph could not read the ${kind} proof file's label (${(err as { statusCode?: number })?.statusCode ?? 'error'})`;
  }
  const list = res?.value?.labels ?? res?.labels;
  const ids = Array.isArray(list)
    ? list.map((l: Json) => (typeof l?.sensitivityLabelId === 'string' ? l.sensitivityLabelId.toLowerCase() : '')).filter(Boolean)
    : [];
  if (ids.length === 0) return `Graph answered no labels for the ${kind} proof file: label support for ${kind === 'PDF' ? 'PDFs ' : ''}is off, or the label hasn't settled`;
  if (!ids.includes(proof.labelId)) return `Graph didn't return the known label for the ${kind} proof file`;
  return null;
}

/**
 * Prove label support with `graph`, a client restricted to the proof site.
 * Throws SiteRefused('label-proof-missing') naming what failed.
 */
export async function proveLabelSupport(graph: GraphLike, proof: LabelProofSettings | null): Promise<void> {
  if (!proof) throw new SiteRefused('label-proof-missing', 'a label is blocked and no label proof is configured');
  const problems = (await Promise.all([proveOne(graph, proof, proof.wordItemId, 'Word'), proveOne(graph, proof, proof.pdfItemId, 'PDF')]))
    .filter((p): p is string => p !== null);
  if (problems.length > 0) {
    console.error(`[siteIndex] ALERT label support not proved (${problems.join('; ')}). No shared site is read while a label is blocked.`);
    throw new SiteRefused('label-proof-missing', problems.join('; '));
  }
}
