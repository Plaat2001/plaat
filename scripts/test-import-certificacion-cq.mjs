// Arnès de test del parser de certificacions econòmiques mensuals (SURIS/CERTIS...) per al
// creuament amb Materiales CQ. Extreu parseExcelCertificacionCQ del propi App.jsx (mateix
// patró que scripts/test-import-cq.mjs) i el prova contra un Excel real passat per argument.
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';

const archivo = process.argv[2];
assert.ok(archivo, 'Uso: node scripts/test-import-certificacion-cq.mjs <ruta al .xlsx>');

const src = readFileSync(new URL('../src/App.jsx', import.meta.url), 'utf8');
function extreuFuncio(nom) {
  const i = src.indexOf(`function ${nom}(`);
  assert.ok(i !== -1, `no se encontró function ${nom}`);
  const fi = src.indexOf('\n}', i);
  return src.slice(i, fi + 2);
}

const { parseExcelCertificacionCQ } = (new Function(
  'XLSX',
  `${extreuFuncio('parseExcelCertificacionCQ')}\nreturn { parseExcelCertificacionCQ };`
))(XLSX);

const buf = readFileSync(archivo);
const { partidas, sheetName, error } = parseExcelCertificacionCQ(new Uint8Array(buf));

console.log('Hoja leída:', sheetName);
if (error) console.log('ERROR:', error);
console.log(`Partidas con actividad nueva este mes: ${partidas.length}`);
for (const p of partidas.slice(0, 15)) {
  console.log(`  ${p.codigo}\t${p.titulo}\t% mes actual: ${p.pctMes}%\t% a origen: ${p.pctAOrigen}%\timporte mes: ${p.importeMes}`);
}
if (partidas.length > 15) console.log(`  … y ${partidas.length - 15} más`);

assert.ok(!error, `no se esperaba error: ${error}`);
assert.ok(partidas.length > 20, 'se esperaban varias decenas de partidas con actividad este mes');
for (const p of partidas) {
  assert.ok(p.codigo, 'partida sin código');
  assert.ok(p.titulo, 'partida sin título');
  assert.equal(typeof p.pctMes, 'number');
  assert.ok(p.importeMes > 0, `partida ${p.codigo} sin actividad este mes (no debería haberse incluido)`);
}
const cable = partidas.find(p => p.codigo === 'EL.03.01.01.02');
assert.ok(cable, 'no se encontró la partida EL.03.01.01.02 (cable RZ1-K 5x16mm2)');
assert.ok(Math.abs(cable.pctMes - 95.66) < 0.5, `% mes actual esperado ~95.66%, obtenido ${cable.pctMes}`);

console.log('\n✓ Todas las comprobaciones pasaron.');
