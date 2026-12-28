// Arnès de test del importador del Excel real de CQ (_Seguiment_CQ.xlsm).
// Extreu parseExcelCQ (i les seves dependències DOCS_CQ/ESTADOS_DOC_CQ) del propi App.jsx
// per no duplicar la lògica, i la prova contra un .xlsm real passat per argument.
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';

const archivo = process.argv[2];
assert.ok(archivo, 'Uso: node scripts/test-import-cq.mjs <ruta al .xlsm>');

const src = readFileSync(new URL('../src/App.jsx', import.meta.url), 'utf8');
function extreuConst(nom) {
  const i = src.indexOf(`const ${nom} = `);
  assert.ok(i !== -1, `no se encontró const ${nom}`);
  const fi = src.indexOf(src[src.indexOf('= ', i) + 2] === '[' ? '\n];' : '\n};', i);
  return src.slice(i, fi + 3);
}
function extreuFuncio(nom) {
  const i = src.indexOf(`function ${nom}(`);
  assert.ok(i !== -1, `no se encontró function ${nom}`);
  const fi = src.indexOf('\n}', i);
  return src.slice(i, fi + 2);
}

const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const { parseExcelCQ } = (new Function(
  'XLSX', 'uid',
  `${extreuConst('DOCS_CQ')}\n${extreuConst('ESTADOS_DOC_CQ')}\n${extreuFuncio('parseExcelCQ')}\nreturn { parseExcelCQ };`
))(XLSX, uid);

const buf = readFileSync(archivo);
const { capitulos, noReconocidas } = parseExcelCQ(new Uint8Array(buf));

const totalPrs = capitulos.reduce((s, c) => s + c.prs.length, 0);
const totalMats = capitulos.reduce((s, c) => s + c.prs.reduce((s2, p) => s2 + p.materiales.length, 0), 0);

console.log(`Capítulos: ${capitulos.length}`);
console.log(`Procesos (PR_XXXX): ${totalPrs}`);
console.log(`Materiales: ${totalMats}`);
if (noReconocidas.length) console.log(`\n⚠ ${noReconocidas.length} fila(s) no reconocidas:`, noReconocidas.slice(0, 15));

// Comprobaciones básicas de cordura
assert.ok(capitulos.length > 10, 'se esperaban muchos capítulos (uno por pestaña 00-29)');
assert.ok(totalMats > 100, 'se esperaban muchos materiales');
for (const c of capitulos) {
  assert.ok(c.codigo, `capítulo sin código: ${c.titulo}`);
  for (const p of c.prs) {
    assert.ok(p.materiales.length > 0, `proceso vacío: ${c.titulo} / ${p.titulo}`);
    for (const m of p.materiales) {
      assert.ok(m.numero, `material sin número en ${c.titulo} / ${p.titulo}: ${JSON.stringify(m)}`);
      assert.equal(Object.keys(m.docs).length, 15, `material ${m.numero} no tiene 15 documentos`);
    }
  }
}

// Avisos no bloqueantes: nombres vacíos (código reservado sin definir en el Excel original)
// y números repetidos dentro del mismo capítulo (indicio de una fila mal detectada).
const sinNombre = [];
for (const c of capitulos) {
  const vistos = new Map();
  for (const p of c.prs) for (const m of p.materiales) {
    if (!m.nombre) sinNombre.push(`${c.codigo} / ${p.titulo} / ${m.numero}`);
    const dup = vistos.get(m.numero);
    if (dup) console.log(`  ⚠ número repetido en "${c.titulo}": ${m.numero} ("${dup}" vs "${m.nombre}")`);
    else vistos.set(m.numero, m.nombre);
  }
}
if (sinNombre.length) console.log(`\n${sinNombre.length} materiales sin nombre (código reservado vacío en el Excel):`, sinNombre.slice(0, 10));

// Muestra el primer capítulo con materiales para inspección visual
const c0 = capitulos.find(c => c.prs.some(p => p.materiales.length));
console.log('\nEjemplo — capítulo:', c0.codigo, c0.titulo);
const p0 = c0.prs.find(p => p.materiales.length);
console.log('  proceso:', p0.codigo, p0.titulo);
console.log('  material:', JSON.stringify(p0.materiales[0], null, 1));

console.log('\n✓ Todas las comprobaciones pasaron.');
