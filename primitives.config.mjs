// borrowed-from: mailproof primitives.config.mjs@de6bed1b3c1ce86509ce70aef89b37f0ce505126 (copied, adapted to bareoffice; D14)
import { basename } from 'node:path';
function inferCategory(file) {
  const b = basename(file, '.js');
  if (b === 'index') return 'document';
  return b;
}
export default {
  inferCategory,
  sourceRoots: ['src'],
};
