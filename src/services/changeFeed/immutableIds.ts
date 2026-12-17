/**
 * Immutable Outlook ids for everything the change feed and the index see.
 *
 * Graph's default message id changes when a message moves between folders, so
 * an index keyed on it would orphan an entry on every move. With
 * `Prefer: IdType="ImmutableId"` Graph returns, and accepts, an id that stays
 * the same for the life of the item. Every Graph request the feed makes goes
 * through withImmutableIds, so the ids it reads, the label checks it runs and
 * the ids it hands on are all of the one kind.
 *
 * Drive item ids are already stable, and the header has no effect on them.
 */

import type { Client } from '@microsoft/microsoft-graph-client';

export const IMMUTABLE_ID_PREFERENCE = 'IdType="ImmutableId"';

export type GraphLike = Pick<Client, 'api'>;

/** The value of one Prefer header carrying the immutable-id preference and any others. */
export function preferHeader(...others: string[]): string {
  return [IMMUTABLE_ID_PREFERENCE, ...others].join(', ');
}

/** A client whose every request asks for immutable ids. */
export function withImmutableIds(graph: GraphLike): GraphLike {
  return {
    api: (path: string) => graph.api(path).header('Prefer', IMMUTABLE_ID_PREFERENCE),
  } as GraphLike;
}
