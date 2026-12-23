const svg = (body: string): string =>
  `<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true" focusable="false">${body}</svg>`;

export const icons = {
  reload: svg(
    '<path d="M13.4 8a5.4 5.4 0 1 1-1.6-3.8"/><path d="M13.5 2.5v3.4h-3.4"/>',
  ),
  external: svg(
    '<path d="M9.2 2.5h4.3v4.3"/><path d="M13.5 2.5 7.3 8.7"/><path d="M6.8 3.5H3.2v9.3h9.3V9.2"/>',
  ),
  zoomIn: svg(
    '<circle cx="7" cy="7" r="4.3"/><path d="m10.2 10.2 3.3 3.3"/><path d="M7 5v4M5 7h4"/>',
  ),
  zoomOut: svg(
    '<circle cx="7" cy="7" r="4.3"/><path d="m10.2 10.2 3.3 3.3"/><path d="M5 7h4"/>',
  ),
  fitWidth: svg(
    '<path d="M2.5 6V2.5H6"/><path d="M13.5 6V2.5H10"/><path d="M2.5 10v3.5H6"/><path d="M13.5 10v3.5H10"/>',
  ),
  sun: svg(
    '<circle cx="8" cy="8" r="2.5"/><path d="M8 1.5v1.8M8 12.7v1.8M1.5 8h1.8M12.7 8h1.8M3.4 3.4l1.3 1.3M11.3 11.3l1.3 1.3M12.6 3.4l-1.3 1.3M4.7 11.3l-1.3 1.3"/>',
  ),
  moon: svg('<path d="M13.4 9.9A5.4 5.4 0 0 1 6.1 2.6a5.4 5.4 0 1 0 7.3 7.3Z"/>'),
  outline: svg(
    '<path d="M2.5 4h11"/><path d="M5.5 8h8"/><path d="M5.5 12h8"/><circle cx="3" cy="8" r=".65" fill="currentColor" stroke="none"/><circle cx="3" cy="12" r=".65" fill="currentColor" stroke="none"/>',
  ),
  close: svg('<path d="m3.5 3.5 9 9M12.5 3.5l-9 9"/>'),
  copy: svg(
    '<rect x="5.2" y="5.2" width="8.3" height="8.3" rx="1.2"/><path d="M10.8 5.2V3.6a1.1 1.1 0 0 0-1.1-1.1H3.6a1.1 1.1 0 0 0-1.1 1.1v6.1a1.1 1.1 0 0 0 1.1 1.1h1.6"/>',
  ),
  check: svg('<path d="m3 8.4 3.2 3.2L13 4.8"/>'),
  alert: svg(
    '<path d="M8 2.1 14.5 13.3H1.5L8 2.1Z"/><path d="M8 6.2v3.2"/><circle cx="8" cy="11.2" r=".65" fill="currentColor" stroke="none"/>',
  ),
  info: svg(
    '<circle cx="8" cy="8" r="5.7"/><path d="M8 7v4"/><circle cx="8" cy="4.8" r=".65" fill="currentColor" stroke="none"/>',
  ),
  sheet: svg(
    '<rect x="2.2" y="2.5" width="11.6" height="11" rx="1.2"/><path d="M2.2 6.2h11.6M6.2 6.2v7.3"/>',
  ),
};
