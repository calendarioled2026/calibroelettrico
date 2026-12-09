// Riempie il foglio "1" del modello tabella_cubature_tronchi (ODS) con lunghezze e diametri.
// Layout del foglio: riga 1 = intestazioni; righe 2-51 = tronchi 1-50 (colonne A-D)
// e tronchi 51-100 (colonne E-H). Il volume e' gia' una formula del foglio.
const NS_OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
const NS_TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
const NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
const NS_CALCEXT = 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0';
const TRONCHI_PER_COLONNA = 50;
const MAX_TRONCHI = 2 * TRONCHI_PER_COLONNA;

// Stessa formula della colonna Volume: L * (d/2/100)^2 * 3.14
function volumeTronco(L, d) {
  return L * Math.pow(d / 2 / 100, 2) * 3.14;
}

function numeroOds(v) {
  return String(+v.toFixed(10));
}

function impostaNumero(cella, valore) {
  const doc = cella.ownerDocument;
  cella.setAttributeNS(NS_OFFICE, 'office:value-type', 'float');
  cella.setAttributeNS(NS_OFFICE, 'office:value', numeroOds(valore));
  cella.setAttributeNS(NS_CALCEXT, 'calcext:value-type', 'float');
  while (cella.firstChild) cella.removeChild(cella.firstChild);
  const p = doc.createElementNS(NS_TEXT, 'text:p');
  p.textContent = numeroOds(valore).replace('.', ',');
  cella.appendChild(p);
}

function figli(el, nome) {
  return Array.from(el.childNodes).filter(n => n.nodeType === 1 && n.namespaceURI === NS_TABLE && n.localName === nome);
}

// Le celle identiche e adiacenti possono essere salvate come una sola con "number-columns-repeated":
// le separo, cosi' le prime n colonne sono sempre celle singole.
function espandiCelle(riga, n) {
  let col = 0;
  for (const cella of figli(riga, 'table-cell')) {
    if (col >= n) break;
    const rep = parseInt(cella.getAttributeNS(NS_TABLE, 'number-columns-repeated') || '1', 10);
    if (rep > 1) {
      const quante = Math.min(rep, n - col);
      const copie = rep > quante ? quante : quante - 1;  // la cella originale resta come ultima
      for (let k = 0; k < copie; k++) {
        const copia = cella.cloneNode(true);
        copia.removeAttributeNS(NS_TABLE, 'number-columns-repeated');
        riga.insertBefore(copia, cella);
      }
      if (rep > quante) cella.setAttributeNS(NS_TABLE, 'table:number-columns-repeated', String(rep - quante));
      else cella.removeAttributeNS(NS_TABLE, 'number-columns-repeated');
    }
    col += rep;
  }
}

// righe: [{L: metri, d: cm}, ...]  ->  testo XML di content.xml aggiornato
function riempiTabella(contentXml, righe, nomeFoglio = '1') {
  if (righe.length > MAX_TRONCHI) throw new Error('Il foglio ha spazio per ' + MAX_TRONCHI + ' tronchi');
  const doc = new DOMParser().parseFromString(contentXml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('Modello non leggibile');
  const foglio = Array.from(doc.getElementsByTagNameNS(NS_TABLE, 'table'))
    .find(t => t.getAttributeNS(NS_TABLE, 'name') === nomeFoglio);
  if (!foglio) throw new Error('Foglio "' + nomeFoglio + '" non trovato nel modello');
  const rows = figli(foglio, 'table-row');

  righe.forEach((r, i) => {
    const riga = rows[1 + (i % TRONCHI_PER_COLONNA)];
    espandiCelle(riga, 8);
    const celle = figli(riga, 'table-cell');
    const base = i < TRONCHI_PER_COLONNA ? 0 : 4;
    impostaNumero(celle[base + 1], r.L);                       // Lunghezza m
    impostaNumero(celle[base + 2], r.d);                       // Diametro cm
    impostaNumero(celle[base + 3], volumeTronco(r.L, r.d));    // Volume (valore calcolato, formula intatta)
  });

  return '<?xml version="1.0" encoding="UTF-8"?>\n' + new XMLSerializer().serializeToString(doc.documentElement);
}

if (typeof module !== 'undefined') module.exports = { riempiTabella, volumeTronco };
