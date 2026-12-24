// borrowed-from: mailproof src/mcp/schema.js@53d7e4b
// Changed: cut down to what tools.js uses (`maximum`, type lists and `number` are gone); "a array" now reads "a list".
// A small JSON Schema checker for the flat schemas of tools.js: `type` (string, integer, object or array), `enum`,
// `minimum`, `minItems`, `maxItems`, `items`, `required`, `properties` and `additionalProperties: false`.
// Nothing else is supported because nothing else is used.

/** @type {Record<string, [(v: unknown) => boolean, string]>} */
const TYPES = {
  string: [(v) => typeof v === 'string', 'a string'],
  integer: [Number.isInteger, 'a whole number'],
  object: [(v) => v !== null && typeof v === 'object' && !Array.isArray(v), 'an object'],
  array: [Array.isArray, 'a list'],
};

/**
 * @param {Record<string, any>} schema
 * @param {unknown} value
 * @param {string} [at]  The name of the value in messages.
 * @returns {string | null}  The first problem, or null when the value fits.
 */
export function validate(schema, value, at = 'arguments') {
  const [fits, name] = TYPES[schema.type];
  if (!fits(value)) return `${at} must be ${name}`;
  if (schema.enum && !schema.enum.includes(value)) return `${at} must be one of ${schema.enum.join(', ')}`;
  if (schema.minimum !== undefined && /** @type {number} */ (value) < schema.minimum) return `${at} must be at least ${schema.minimum}`;
  if (Array.isArray(value)) {
    if (schema.minItems !== undefined && value.length < schema.minItems) return `${at} needs at least ${schema.minItems} item(s)`;
    if (schema.maxItems !== undefined && value.length > schema.maxItems) return `${at} takes at most ${schema.maxItems} items`;
    if (schema.items) for (let i = 0; i < value.length; i++) { const p = validate(schema.items, value[i], `${at}[${i}]`); if (p) return p; }
  }
  if (schema.type === 'object') {
    const obj = /** @type {Record<string, unknown>} */ (value);
    for (const k of schema.required ?? []) if (!Object.hasOwn(obj, k)) return `missing "${k}"`;
    if (schema.properties) {
      for (const [k, v] of Object.entries(obj)) {
        const sub = Object.hasOwn(schema.properties, k) ? schema.properties[k] : null;
        if (!sub) { if (schema.additionalProperties === false) return `unknown argument "${k}"`; continue; }
        const p = validate(sub, v, `"${k}"`);
        if (p) return p;
      }
    }
  }
  return null;
}
