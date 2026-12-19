// 12-18 snow maps: pdf.js for the office upload only (turns each PDF page into a JPEG). Never loaded by crew screens.
import * as P from "./pdf.min.mjs";
P.GlobalWorkerOptions.workerSrc = new URL("./pdf.worker.min.mjs", import.meta.url).href;
window.__pdfjs = P; window.dispatchEvent(new Event("pdfjs-ready"));
