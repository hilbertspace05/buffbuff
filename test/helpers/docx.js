// Fixtures de .docx para os testes: um zip com word/document.xml.

import { makeZip } from './zip.js';

export function documentXml(bodyXml) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
${bodyXml}
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;
}

export function paragraphXml(text, { bold = false } = {}) {
  const runProperties = bold ? '<w:rPr><w:b/></w:rPr>' : '';
  return `    <w:p><w:r>${runProperties}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

export function makeDocx(bodyXml, { deflate = true } = {}) {
  return makeZip(
    {
      '[Content_Types].xml': '<?xml version="1.0"?><Types/>',
      'word/document.xml': documentXml(bodyXml)
    },
    { deflate }
  );
}

export function escapeXml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
