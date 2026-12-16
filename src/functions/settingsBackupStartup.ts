import { maybeSnapshotSettings } from '../services/settingsBackup.js';

/**
 * The startup settings snapshot (docs/settings-backup.md). The worker loads
 * every file under dist/functions/ when it starts, so this runs once per
 * replica. It waits a few seconds so the host finishes starting first, and it
 * is the same rate-limited check every request makes, so a request that
 * arrives sooner takes the startup snapshot instead and this one does nothing.
 * Never keeps the process alive and never throws.
 */
const STARTUP_DELAY_MS = 10_000;

setTimeout(() => maybeSnapshotSettings(), STARTUP_DELAY_MS).unref();
