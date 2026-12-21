// The pdf.js viewer components read the core library from globalThis.pdfjsLib when they are evaluated,
// so this module is imported before them.
import * as lib from 'pdfjs-dist';

declare global {
    var pdfjsLib: typeof lib;
}

globalThis.pdfjsLib = lib;

export const pdfjsLib = lib;
