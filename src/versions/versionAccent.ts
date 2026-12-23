const DEFAULT_ACCENT = '#475569';

// One distinct accent per position in the comparison. The oldest selected
// version (the base) uses the neutral first color; the remaining versions use
// blue, violet, magenta, and teal so their diff markers can be told apart.
const VERSION_ACCENTS = [DEFAULT_ACCENT, '#2563eb', '#7c3aed', '#be185d', '#0f766e'];

export function versionAccentForOrder(order: number): string {
  if (!Number.isInteger(order) || order < 0) {
    return DEFAULT_ACCENT;
  }
  return VERSION_ACCENTS[order % VERSION_ACCENTS.length] ?? DEFAULT_ACCENT;
}
