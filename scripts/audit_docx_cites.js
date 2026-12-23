#!/usr/bin/env node
// Audit superscript citation runs in an unpacked OOXML word/document.xml.
// Usage: node audit_docx_cites.js <path-to-word/document.xml>

const fs = require("fs");

const xmlPath = process.argv[2];
if (!xmlPath) {
  console.error("Usage: node audit_docx_cites.js <path-to-word/document.xml>");
  process.exit(1);
}

const xml = fs.readFileSync(xmlPath, "utf8");
const runRe = /<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g;

let supCites = 0;
const nonSupCites = [];
const accidentalSup = [];
let m;

while ((m = runRe.exec(xml)) !== null) {
  const runBody = m[1];
  const isSup = runBody.includes('w:val="superscript"');
  const txt = [...runBody.matchAll(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g)]
    .map(x => x[1])
    .join("");
  if (isSup) {
    if (/^\[\d+(?:[\-–—,，]\d+)*\]$/.test(txt.trim())) {
      supCites++;
    } else if (txt.trim()) {
      accidentalSup.push(txt);
    }
  } else if (/\[\d+/.test(txt)) {
    nonSupCites.push(txt.slice(0, 80));
  }
}

console.log("Valid superscript citation runs:", supCites);
console.log("Other superscript runs (not [N]):", accidentalSup.length, accidentalSup.slice(0, 20));

const nonBib = nonSupCites.filter(
  s => !/^\[\d+\]\s/.test(s) && !/^\[0,\s*1\]/.test(s)
);
console.log("Non-superscript non-bibliography [digit] runs:", nonBib.length);
nonBib.forEach(s => console.log("  ", s));
