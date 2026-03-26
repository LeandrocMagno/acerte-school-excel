const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

async function fixVisibility(filePath) {
  const abs = path.resolve(filePath);
  const original = fs.readFileSync(abs);
  const zip = await JSZip.loadAsync(original);

  const workbookEntry = zip.file('xl/workbook.xml');
  if (!workbookEntry) {
    throw new Error('xl/workbook.xml nao encontrado no arquivo.');
  }

  let workbookXml = await workbookEntry.async('string');
  const before = workbookXml;

  workbookXml = workbookXml.replace(/workbookView([^>]*?)visibility="hidden"/g, 'workbookView$1visibility="visible"');

  if (workbookXml === before) {
    console.log(`Nenhuma alteracao necessaria em: ${abs}`);
    return;
  }

  zip.file('xl/workbook.xml', workbookXml);
  const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(abs, out);
  console.log(`Visibilidade corrigida em: ${abs}`);
}

const target = process.argv[2];
if (!target) {
  console.error('Uso: node scripts/fix_xlsm_visibility.js <arquivo.xlsm>');
  process.exit(1);
}

fixVisibility(target).catch((err) => {
  console.error('Falha ao corrigir visibilidade:', err.message);
  process.exit(1);
});
