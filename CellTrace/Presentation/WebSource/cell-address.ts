// Cell addresses: column letters, A1 parsing, ranges, sheet-qualified names and merged-cell selection.
// Match C#'s OrdinalIgnoreCase: upper-case one character at a time and keep any character whose
// upper case is longer (toUpperCase turns ß into SS, which C# never treats as equal).
const norm = (s: string) =>
    Array.from(s, ch => {
      const upper = ch.toUpperCase();
      return upper.length === ch.length ? upper : ch;
    }).join(''),
  // A cell's name as the user reads it, such as 売上!B5.
  cellName = (sheet: string, addr: string) => sheet + '!' + addr,
  // The same text used as a key for one cell; typed apart so an address or a label is never used as a key.
  cellId = (sheet: string, addr: string) => (sheet + '!' + addr) as CellId,
  a1 = (r: number, c: number) => ab(c) + r;
type CellId = string & { readonly cellIdBrand: never };
function ab(n: number) {
  let s = '';
  for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
function pt(a: string): CellPosition | null {
  const m = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i.exec(a);
  if (!m) return null;
  let c = 0;
  for (const k of norm(m[1])) c = c * 26 + k.charCodeAt(0) - 64;
  const r = Number(m[2]);
  return c <= 16384 && r <= 1048576 ? { r, c, addr: a1(r, c) } : null;
}
function rect(s: string): (Bounds & { addr: string }) | null {
  const parts = s.split(':');
  if (parts.length > 2) return null;
  const a = pt(parts[0]),
    b = pt(parts[1] ?? parts[0]);
  if (!a || !b) return null;
  const r1 = Math.min(a.r, b.r),
    r2 = Math.max(a.r, b.r),
    c1 = Math.min(a.c, b.c),
    c2 = Math.max(a.c, b.c);
  return { r1, r2, c1, c2, addr: a1(r1, c1) + (r1 === r2 && c1 === c2 ? '' : ':' + a1(r2, c2)) };
}
const includes = (r: Bounds, p: Pick<CellPosition, 'r' | 'c'>) =>
  r.r1 <= p.r && p.r <= r.r2 && r.c1 <= p.c && p.c <= r.c2;

// Normalize selection only; formula references still identify the exact Excel address.
function selectionAddress(address: string, merges: readonly Bounds[]): string {
  const point = pt(address);
  if (!point) return address;
  const merge = merges.find(range => includes(range, point));
  return merge ? a1(merge.r1, merge.c1) : point.addr;
}
const sn = (s: string) => (s[0] === "'" ? s.slice(1, -1).replace(/''/g, "'") : s);
const findSheetName = (s: string, sheets: ReadonlyMap<string, SheetDto>) => sheets.get(norm(sn(s)))?.name;
const split = (s: string): [string | null, string] => {
  const k = s.lastIndexOf('!');
  return k < 0 ? [null, s] : [s.slice(0, k), s.slice(k + 1)];
};
