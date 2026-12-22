/**
 * Immutable Outlook ids.
 *
 * Graph's default message id changes when a message moves between folders, so
 * an index keyed on it would orphan an entry on every move. With
 * `Prefer: IdType="ImmutableId"` Graph returns, and accepts, an id that stays
 * the same for the life of the item, as long as it stays in the same mailbox.
 * Every Graph request the change feed makes goes through withImmutableIds, so
 * the ids it reads, the label checks it runs and the ids it hands on are all of
 * the one kind.
 *
 * Every read of one message by id goes through it too: read_message,
 * get_attachments, the search_by_meaning live read and the index batch read.
 * Graph's documentation promises an immutable id is accepted with the header,
 * so a read sends it, and the id that read reports back is the immutable one.
 * A default id is still accepted.
 *
 * Drive item ids and mail folder ids are already stable, and the header has no
 * effect on them.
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
