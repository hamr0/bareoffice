// Part B: loaded with --import. The server kills itself at the atomic rename of the document, so it always dies after the
// ledger line was appended and before the file changes. Only the document named by M1_KILL_AT: the check-first run on a
// private copy renames too.
import fs from 'node:fs';

const rename = fs.renameSync;
fs.renameSync = (from, to) => {
  if (to === process.env.M1_KILL_AT) process.kill(process.pid, 'SIGKILL');
  return rename(from, to);
};
