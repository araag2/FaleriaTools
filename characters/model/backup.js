/** Copies of files: one with all of them, and when to remind the user to make one. */

const TYPE = "faleria-backup";
const WEEK = 7 * 24 * 60 * 60 * 1000;

/** `kind` is as in store.js, such as "character". */
export const makeBackup = (kind, files) => ({type: TYPE, version: 1, kind, files});
/** The files in what was read: all of a backup of that kind, or the one that it is. */
export const filesIn = (json, kind) => json?.type === TYPE && json.kind === kind && Array.isArray(json.files) ? json.files : [json];

/** Whether it has changes that are only on this device, for longer than a week after the last copy, or after it was made. */
export const needsCopy = ({changed, exported, created}, now) => changed > (exported ?? 0) && now - (exported ?? created ?? 0) > WEEK;
