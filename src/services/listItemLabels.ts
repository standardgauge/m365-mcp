/**
 * The sensitivity label gate for SharePoint list items.
 *
 * A row of a document library is a file, and its fields carry the file's name
 * (`FileLeafRef`, `Title`), so a library row is judged by its file's label and
 * dropped when that label is blocked or can't be read, as a folder listing
 * drops the file. A row of a plain list has no file and is returned as it is.
 *
 * Whether the list is a library is asked once per call (`/lists/{id}/drive`,
 * which only a library has), and only while a label is blocked. A library is
 * then read with its rows' drive items expanded, so each file costs the one
 * label lookup a folder listing makes for it; folder rows cost nothing. A row
 * whose file can't be addressed is dropped, and so is every row of a list
 * whose kind can't be told.
 */
import type { Client } from '@microsoft/microsoft-graph-client';
import { GraphError } from '@microsoft/microsoft-graph-client';
import type { LabelGate } from './sensitivityLabels.js';

type GraphLike = Pick<Client, 'api'>;

/** The plain read: fields only. */
export const LIST_ITEMS_EXPAND = 'fields';
/** A library read: the fields, and enough of each row's drive item to judge its file. */
export const LIBRARY_ITEMS_EXPAND = 'fields,driveItem($select=id,name,size,folder)';

interface LabelPlan {
  /** The `$expand` the list-items read uses. */
  expand: string;
  /** The rows that may be returned, in order. */
  filter<T>(rows: T[]): Promise<T[]>;
}

/** A row's drive item, as LIBRARY_ITEMS_EXPAND returns it. */
interface RowDriveItem { id?: string; name?: string; size?: number; folder?: unknown }

/** How a read of `/sites/{siteId}/lists/{listId}/items` applies the label gate. */
export async function listItemLabelPlan(graph: GraphLike, gate: LabelGate, siteId: string, listId: string): Promise<LabelPlan> {
  const keepAll: LabelPlan = { expand: LIST_ITEMS_EXPAND, filter: async (rows) => rows };
  if (!(await gate.active())) return keepAll;

  let driveId: string | null;
  try {
    const drive = (await graph.api(`/sites/${siteId}/lists/${listId}/drive`).select('id').get()) as { id?: unknown } | undefined;
    driveId = typeof drive?.id === 'string' && drive.id ? drive.id : null;
  } catch (err) {
    // A plain list has no drive. Any other failure leaves the list's kind unknown.
    if (err instanceof GraphError && err.statusCode === 404) return keepAll;
    driveId = null;
  }

  return {
    expand: driveId ? LIBRARY_ITEMS_EXPAND : LIST_ITEMS_EXPAND,
    async filter<T>(rows: T[]): Promise<T[]> {
      const candidates = rows.map((row) => {
        const di = (row as { driveItem?: RowDriveItem }).driveItem;
        return { row, id: di?.id, name: di?.name, size: di?.size, folder: di?.folder };
      });
      // Without a drive id no row can be addressed, so every row is dropped and audited.
      const kept = await gate.filterDriveItems(graph, candidates, (c) => (driveId && c.id ? `/drives/${driveId}/items/${c.id}` : null), 'listing');
      return kept.map((c) => c.row);
    },
  };
}
