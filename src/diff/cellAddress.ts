/** Zero-based column index → Excel column label (0 → A, 26 → AA). */
export function columnName(index: number): string {
  let name = '';
  let current = index;
  while (current >= 0) {
    name = String.fromCharCode(65 + (current % 26)) + name;
    current = Math.floor(current / 26) - 1;
  }
  return name;
}

export function cellAddress(absoluteRow: number, absoluteCol: number): string {
  return `${columnName(absoluteCol)}${absoluteRow + 1}`;
}
