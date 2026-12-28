// Deriva el "perfil de documentos exigibles por proceso" (PR_XXXX / PQ-XXXX) a partir de
// Excels _Seguiment_CQ.xlsm REALES ya rellenados por una persona que leyó el PCQ. No usa IA:
// agrega, por cada columna de documento, si en los materiales de ese proceso ha aparecido
// alguna vez "exigido" (F/X/C — el documento aplica) o "voluntario" (V) o siempre vacío.
// Criterio deliberadamente inclusivo (basta UNA muestra, no mayoría): con pocas muestras por
// proceso es preferible sugerir de más y que se revise/quite a mano, que omitir en silencio
// un documento que sí hacía falta. Así, al dar de alta un material nuevo bajo un proceso ya
// visto, se le pueden poner las F (y V) de partida en vez de empezar las 15 casillas en blanco.
//
// Uso: node scripts/derivar-perfiles-cq.mjs <excel1.xlsm> [excel2.xlsm ...]
// Escribe/actualiza src/data/perfilesProcesoCQ.json (lo único que usa la app) y
// scripts/perfiles-conteos.json (conteos crudos, fuera de src/ para no bundlearlos al cliente;
// acumulativo entre ejecuciones para poder ir sumando más Excels de otras obras).
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';

const archivos = process.argv.slice(2);
assert.ok(archivos.length, 'Uso: node scripts/derivar-perfiles-cq.mjs <excel1.xlsm> [excel2.xlsm ...]');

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
const { parseExcelCQ, DOCS_CQ } = (new Function(
  'XLSX', 'uid',
  `${extreuConst('DOCS_CQ')}\n${extreuConst('ESTADOS_DOC_CQ')}\n${extreuFuncio('parseExcelCQ')}\nreturn { parseExcelCQ, DOCS_CQ };`
))(XLSX, uid);

const outPath = new URL('../src/data/perfilesProcesoCQ.json', import.meta.url);
const conteosPath = new URL('../scripts/perfiles-conteos.json', import.meta.url);
const acumulado = existsSync(conteosPath) ? JSON.parse(readFileSync(conteosPath, 'utf8')) : {};

for (const archivo of archivos) {
  const buf = readFileSync(archivo);
  const { capitulos } = parseExcelCQ(new Uint8Array(buf));
  for (const cap of capitulos) {
    for (const pr of cap.prs) {
      if (!pr.codigo || !pr.materiales.length) continue;
      const entrada = acumulado[pr.codigo] || { titulo: pr.titulo, muestras: 0, conteos: {} };
      DOCS_CQ.forEach(d => { if (!entrada.conteos[d.key]) entrada.conteos[d.key] = { exigido: 0, voluntario: 0, vacio: 0 }; });
      for (const m of pr.materiales) {
        entrada.muestras++;
        DOCS_CQ.forEach(d => {
          const v = m.docs[d.key];
          if (v === 'F' || v === 'X' || v === 'C') entrada.conteos[d.key].exigido++;
          else if (v === 'V') entrada.conteos[d.key].voluntario++;
          else entrada.conteos[d.key].vacio++;
        });
      }
      acumulado[pr.codigo] = entrada;
    }
  }
  console.log(`${archivo}: procesado`);
}

// Perfil final: por cada proceso, decide 'F'/'V'/'' por columna (ver criterio arriba: basta
// una muestra exigida/voluntaria, no mayoría).
const perfiles = {};
for (const [codigo, entrada] of Object.entries(acumulado)) {
  const docs = {};
  DOCS_CQ.forEach(d => {
    const c = entrada.conteos[d.key];
    docs[d.key] = c.exigido > 0 ? 'F' : c.voluntario > 0 ? 'V' : '';
  });
  perfiles[codigo] = { titulo: entrada.titulo, docs, muestras: entrada.muestras };
}

writeFileSync(conteosPath, JSON.stringify(acumulado, null, 1), 'utf8');
writeFileSync(outPath, JSON.stringify({ perfiles, generadoEn: new Date().toISOString() }, null, 1), 'utf8');
console.log(`\n${Object.keys(perfiles).length} procesos con perfil derivado.`);
console.log('\nEjemplo — proceso 1711:', JSON.stringify(perfiles['1711'], null, 1));
console.log('\nEjemplo — proceso 0511:', JSON.stringify(perfiles['0511'], null, 1));
