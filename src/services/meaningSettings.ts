/**
 * The switch for search_by_meaning (docs/search-by-meaning.md), on its own so
 * the tool manifest can read it without loading the search itself.
 */

/** True when SEARCH_BY_MEANING_ENABLED is `true`. Read on every call, so turning it off takes effect at once. */
export function searchByMeaningEnabled(): boolean {
  return (process.env.SEARCH_BY_MEANING_ENABLED ?? '').trim().toLowerCase() === 'true';
}
