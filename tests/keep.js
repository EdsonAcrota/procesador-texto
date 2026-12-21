/* Guardar sobre un .docx existente: solo cambia lo editado y se conserva lo que el editor no muestra. */
module.exports = async function (PT, check, ok) {
  const O = PT.ops, R = PT.runs;
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const WT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  const box = '<w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="300000"/><wp:docPr id="7" name="Cuadro"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>Texto del cuadro</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const sect = (extra, type) => '<w:sectPr>' + (extra || '') + (type ? '<w:type w:val="' + type + '"/>' : '') + '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1701" w:bottom="1417" w:left="1701" w:header="708" w:footer="708" w:gutter="100"/><w:cols w:num="2" w:space="708"/></w:sectPr>';
  const t = (x, rpr) => '<w:r>' + (rpr ? '<w:rPr>' + rpr + '</w:rPr>' : '') + '<w:t xml:space="preserve">' + x + '</w:t></w:r>';
  const styles = HEAD + '<w:styles ' + NS + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Ttulo1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:link w:val="Ttulo1Car"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Ttulo2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="00B050"/></w:rPr></w:style><w:style w:type="character" w:styleId="Ttulo1Car"><w:name w:val="Título 1 Car"/></w:style><w:style w:type="table" w:styleId="MiTabla"><w:name w:val="Mi tabla"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr></w:style></w:styles>';
  const numbering = HEAD + '<w:numbering ' + NS + '><w:abstractNum w:abstractNumId="4"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Art. %1"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="9"><w:abstractNumId w:val="4"/></w:num></w:numbering>';
  async function pack(body, more) {
    more = more || {};
    const parts = Object.assign({
      '_rels/.rels': HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + REL + 'officeDocument" Target="word/document.xml"/></Relationships>',
      'word/document.xml': HEAD + '<w:document ' + NS + '><w:body>' + body + '</w:body></w:document>',
      'word/styles.xml': styles, 'word/numbering.xml': numbering, 'word/raro.xml': '<x/>',
      'word/_rels/document.xml.rels': HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + REL + 'styles" Target="styles.xml"/><Relationship Id="rId2" Type="' + REL + 'numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="' + REL + 'image" Target="media/foto.png"/><Relationship Id="rId4" Type="' + REL + 'header" Target="header1.xml"/>' + (more.rels || '') + '</Relationships>',
      'word/header1.xml': HEAD + '<w:hdr ' + NS + '><w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr>' + t('Encabezado') + box + '</w:p></w:hdr>',
      'word/media/foto.png': new Uint8Array(Buffer.from(PNG, 'base64')),
      '[Content_Types].xml': HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="' + WT + 'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="' + WT + 'styles+xml"/><Override PartName="/word/numbering.xml" ContentType="' + WT + 'numbering+xml"/><Override PartName="/word/header1.xml" ContentType="' + WT + 'header+xml"/>' + (more.types || '') + '</Types>',
    }, more.parts);
    return (await PT.zip.zip(Object.keys(parts).map((name) => ({ name, data: parts[name] })))).arrayBuffer();
  }
  const open = async (body, more) => PT.docx.read(await pack(body, more));
  async function save(doc) {
    const buf = await (await PT.docx.write(doc)).arrayBuffer(), z = PT.zip.unzip(buf);
    const back = await PT.docx.read(buf);
    // lo guardado debe leerse igual que lo que había en pantalla
    const plain = (d, s) => d.parasOf(s).map((id) => d.paraText(id));
    check('lo guardado coincide con la pantalla', plain(back, 'body'), plain(doc, 'body'));
    return { z, back, xml: await z.text('word/document.xml'), part: (n) => z.text(n) };
  }
  const id = (d, i) => d.parasOf('body')[i];
  const type = (d, i, off, text) => d.tx('x', () => O.insertText(d, O.caret({ id: id(d, i), off }), text));
  const has = (name, text, part) => ok(name, text.includes(part));
  const P = (inner, ppr) => '<w:p w:rsidR="00AA">' + (ppr ? '<w:pPr>' + ppr + '</w:pPr>' : '') + inner + '</w:p>';
  const HDR = '<w:headerReference w:type="default" r:id="rId4"/>';

  {
    const body = P(t('Uno', '<w:lang w:val="es-PE"/>'), '<w:tabs><w:tab w:val="left" w:pos="1234"/></w:tabs>') + P(t('Dos')) + P(box) + sect(HDR);
    const d = await open(body);
    const same = await save(d);
    has('sin cambios, el documento queda idéntico', same.xml, body);
    check('sin cambios, se conservan todas las partes', same.z.names().sort(), PT.zip.unzip(await pack(body)).names().sort());
    type(d, 0, 3, ' más');
    const s = await save(d);
    has('el párrafo no tocado queda literal', s.xml, P(t('Dos')) + P(box) + sect(HDR));
    has('tabulaciones del párrafo editado', s.xml, '<w:pPr><w:tabs><w:tab w:val="left" w:pos="1234"/></w:tabs></w:pPr>');
    has('formato no visible del texto editado', s.xml, '<w:rPr><w:lang w:val="es-PE"/></w:rPr><w:t xml:space="preserve">Uno más</w:t>');
    has('atributos del párrafo editado', s.xml, '<w:p w:rsidR="00AA"><w:pPr><w:tabs>');
    check('estilos literales', await s.part('word/styles.xml'), styles);
    check('partes desconocidas', await s.part('word/raro.xml'), '<x/>');
    has('columnas de texto', s.xml, '<w:cols w:num="2" w:space="708"/>');
    d.undo();
    has('deshacer devuelve el original', (await save(d)).xml, body);
  }
  {
    // cuadro de texto en medio de un párrafo editado o eliminado
    const d = await open(P(t('Antes ') + box + t('después')) + P(t('Fin')) + sect());
    check('se avisa de lo que no se ve', d.importInfo.lostObjects, 1);
    type(d, 0, 13, '!');
    has('editar junto a un cuadro de texto', (await save(d)).xml, box);
    d.tx('b', () => O.deleteRange(d, { id: id(d, 0), off: 2 }, { id: id(d, 0), off: 10 }));
    has('borrar alrededor de un cuadro de texto', (await save(d)).xml, box);
    d.tx('b', () => d.replace('body', 0, 1, []));
    const buf = PT.zip.unzip(await (await PT.docx.write(d)).arrayBuffer());
    has('borrar el párrafo no borra lo que no se veía', await buf.text('word/document.xml'), box);
  }
  {
    // dividir y unir párrafos
    const ppr = '<w:tabs><w:tab w:val="left" w:pos="999"/></w:tabs>';
    const d = await open(P(t('Hola mundo', '<w:lang w:val="es-PE"/>'), ppr) + P(t('Otro')) + sect());
    d.tx('i', () => O.split(d, { id: id(d, 0), off: 4 }));
    const s = await save(d);
    check('las dos mitades conservan las tabulaciones', s.xml.split('w:pos="999"').length - 1, 2);
    check('las dos mitades conservan el idioma', s.xml.split('es-PE').length - 1, 2);
  }
  {
    // secciones: el salto sobrevive a la edición y a borrar su párrafo
    const d = await open(P(t('A'), sect('', 'nextPage')) + P(t('B')) + sect(HDR));
    check('la segunda sección empieza en otra página', !!d.block(id(d, 1)).pb, true);
    type(d, 0, 1, '1'); type(d, 1, 1, '2');
    const s = await save(d);
    check('dos secciones tras editar', s.xml.split('<w:sectPr>').length - 1, 2);
    ok('sin salto de página duplicado', !s.xml.includes('pageBreakBefore'));
    let err = null;
    d.tx('h', () => O.insertText(d, O.caret({ id: d.parasOf('hdr')[0], off: 0 }), 'X'));
    try { await PT.docx.write(d); } catch (e) { err = e; }
    ok('encabezado con varias secciones: se niega a guardar', err && err.keep);
    d.undo();
    d.tx('b', () => d.replace('body', 0, 1, []));
    const z = PT.zip.unzip(await (await PT.docx.write(d)).arrayBuffer());
    check('dos secciones tras borrar el párrafo', (await z.text('word/document.xml')).split('<w:sectPr>').length - 1, 2);
  }
  {
    // salto de página al final de un párrafo: pertenece al siguiente en pantalla
    const br = '<w:r><w:br w:type="page"/></w:r>';
    const count = (x) => x.split('w:type="page"').length + x.split('<w:pageBreakBefore/>').length - 2;
    const d = await open(P(t('A') + br) + P(t('B')) + P(t('C')) + sect());
    ok('B empieza página', d.block(id(d, 1)).pb);
    type(d, 0, 1, '1'); type(d, 1, 1, '2');
    check('un solo salto tras editar', count((await save(d)).xml), 1);
    d.tx('p', () => d.put(PT.para.with(d.block(id(d, 1)), { pb: null })));
    check('salto quitado', count((await save(d)).xml), 0);
    d.undo();
    d.tx('b', () => d.replace('body', 0, 1, []));
    const s = await save(d);
    check('un salto tras borrar el primer párrafo', count(s.xml), 1);
    ok('sin párrafos de sobra', s.back.parasOf('body').length === 2);
  }
  {
    // campos, marcadores, controles de contenido e imágenes en el mismo párrafo
    const ref = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF fig1 \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + t('Figura 1') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const sdt = '<w:sdt><w:sdtPr><w:alias w:val="Cliente"/></w:sdtPr><w:sdtContent>' + t('ACME') + '</w:sdtContent></w:sdt>';
    const pic = '<w:r><w:drawing><wp:inline distT="0"><wp:extent cx="127000" cy="127000"/><wp:docPr id="3" name="Foto"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId3"/><a:srcRect l="1000"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const mark = ['<w:bookmarkStart w:id="0" w:name="fig1"/>', '<w:bookmarkEnd w:id="0"/>'];
    const d = await open(P(mark[0] + t('Ver ') + ref + t(' de ') + sdt + mark[1] + pic + t(' fin')) + sect());
    type(d, 0, 2, 'X');
    let s = await save(d);
    for (const [n, x] of [['referencia', ref], ['control de contenido', sdt], ['imagen recortada', pic], ['marcador', mark[0]], ['fin de marcador', mark[1]]]) has('al escribir se conserva: ' + n, s.xml, x);
    d.tx('t', () => { const p = d.block(id(d, 0)); d.put(PT.para.with(p, { runs: R.normalize([{ x: 'nuevo ', m: PT.marks.EMPTY }].concat(p.runs.filter((r) => r.o), [{ x: ' cambio', m: PT.marks.EMPTY }])) })); });
    s = await save(d);
    has('la imagen conserva su recorte aunque cambie todo lo demás', s.xml, pic);
    check('campos equilibrados', [s.xml.split('"begin"').length, s.xml.split('"end"').length], [1, 1]);
    d.tx('b', () => { const p = d.block(id(d, 0)); d.put(PT.para.with(p, { runs: [{ x: 'nada', m: PT.marks.EMPTY }] })); });
    s = await save(d);
    ok('la imagen borrada sale del archivo', !s.z.has('word/media/foto.png'));
  }
  {
    // tablas
    const tc = (x, pr) => '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>' + (pr || '') + '</w:tcPr>' + P(t(x)) + '</w:tc>';
    const edge = '<w:tcBorders><w:left w:val="double" w:sz="12" w:color="FF0000"/></w:tcBorders>';
    const rows = [0, 1, 2].map((r) => '<w:tr w:rsidR="00BB"><w:trPr><w:cantSplit/></w:trPr>' + tc('a' + r, edge) + tc('b' + r) + '</w:tr>');
    const pr = '<w:tblPr><w:tblStyle w:val="MiTabla"/><w:tblW w:w="5000" w:type="pct"/><w:tblCellMar><w:left w:w="20" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>';
    const d = await open('<w:tbl>' + pr + rows.join('') + '</w:tbl>' + P(t('Fin')) + sect());
    const tb = () => d.body.find((b) => b.t === 'table');
    d.tx('x', () => O.insertText(d, O.caret({ id: tb().rows[1].cells[0].blocks[0].id, off: 2 }), '!'));
    let s = await save(d);
    has('editar una celda no toca las otras filas', s.xml, pr + rows[0]);
    has('editar una celda conserva la última fila', s.xml, rows[2] + '</w:tbl>');
    has('bordes de la celda editada', s.xml, edge + '</w:tcPr><w:p w:rsidR="00AA"><w:r><w:t xml:space="preserve">a1!');
    const sel = (r, c) => ({ id: tb().rows[r].cells[c].blocks[0].id, off: 0 });
    d.tx('f', () => O.tableOp(d, tb().id, 'rowBelow', { r1: 1, r2: 1, c1: 0, c2: 0 }));
    s = await save(d);
    check('fila nueva', s.back.body[0].rows.length, 4);
    check('la fila nueva copia los bordes', s.xml.split(edge).length - 1, 4);
    has('filas intactas al insertar', s.xml, rows[2]);
    d.undo();
    d.tx('d', () => { const T = tb(); d.put(Object.assign({}, T, { rows: [T.rows[2], T.rows[0]] })); });
    s = await save(d);
    has('ordenar y borrar filas', s.xml, pr + rows[2] + rows[0] + '</w:tbl>');
    d.tx('c', () => { const T = tb(); d.put(Object.assign({}, T, { rows: T.rows.map((r, i) => (i ? r : Object.assign({}, r, { cells: r.cells.map((c, k) => (k ? c : Object.assign({}, c, { bg: '#ffff00' }))) }))) })); });
    s = await save(d);
    has('color de celda con sus bordes', s.xml, edge + '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>');
    d.tx('k', () => { const T = tb(); d.put(Object.assign({}, T, { cols: T.cols.concat(50), rows: T.rows.map((r) => Object.assign({}, r, { cells: r.cells.concat(PT.blocks.cell([PT.blocks.p('n')])) })) })); });
    s = await save(d);
    check('columna nueva', [s.back.body[0].cols.length, s.xml.includes('MiTabla'), s.xml.split(edge).length - 1], [3, true, 2]);
  }
  {
    // listas y estilos del documento
    const li = (x) => P(t(x), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr>');
    const d = await open(P(t('Título'), '<w:pStyle w:val="Ttulo1"/>') + li('uno') + li('dos') + sect());
    check('estilos del documento disponibles aunque no se usen', d.styles.h2.r.fc, '#00b050');
    d.tx('i', () => O.split(d, { id: id(d, 1), off: 3 }));
    let s = await save(d);
    check('el elemento nuevo sigue en la misma lista', s.xml.split('<w:numId w:val="9"/>').length - 1, 3);
    check('numeración literal', await s.part('word/numbering.xml'), numbering);
    d.tx('l', () => O.toggleList(d, [id(d, 4 - 1)], 'bullet'));
    s = await save(d);
    has('lista nueva añadida sin tocar las demás', await s.part('word/numbering.xml'), 'Art. %1');
    check('lista nueva', s.back.lists[s.back.block(id(s.back, 3)).ls.id].k, 'bullet');
    d.tx('e', () => O.applyStyle(d, [id(d, 1)], 'h2'));
    s = await save(d);
    has('usa el estilo que ya tiene el documento', s.xml, '<w:pStyle w:val="Ttulo2"/>');
    d.tx('e', () => O.applyStyle(d, [id(d, 1)], 'quote'));
    d.tx('s', () => d.set(['styles', 'h1', 'r'], Object.assign({}, d.styles.h1.r, { fs: 30 })));
    s = await save(d);
    const st = await s.part('word/styles.xml');
    has('estilo modificado', st, '<w:sz w:val="60"/>');
    has('el estilo modificado conserva sus vínculos', st, '<w:link w:val="Ttulo1Car"/>');
    has('estilo nuevo añadido', st, 'w:styleId="Quote"');
    has('estilo de tabla intacto', st, 'w:styleId="MiTabla"');
    check('cita al volver a abrir', s.back.block(id(s.back, 1)).st, 'quote');
  }
  {
    // notas, comentarios, vínculos, imagen nueva y encabezado
    const comments = HEAD + '<w:comments ' + NS + '><w:comment w:id="5" w:author="Ana" w:date="2026-01-01T00:00:00Z" w:initials="A"><w:p>' + t('Revisar', '<w:i/>') + '</w:p></w:comment></w:comments>';
    const endnotes = HEAD + '<w:endnotes ' + NS + '><w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r>' + t(' Nota final') + '</w:p></w:endnote></w:endnotes>';
    const more = {
      parts: { 'word/comments.xml': comments, 'word/endnotes.xml': endnotes },
      rels: '<Relationship Id="rId8" Type="' + REL + 'comments" Target="comments.xml"/><Relationship Id="rId9" Type="' + REL + 'endnotes" Target="endnotes.xml"/>',
      types: '<Override PartName="/word/comments.xml" ContentType="' + WT + 'comments+xml"/><Override PartName="/word/endnotes.xml" ContentType="' + WT + 'endnotes+xml"/>',
    };
    const cref = '<w:r><w:commentReference w:id="5"/></w:r>', nref = '<w:r><w:endnoteReference w:id="2"/></w:r>';
    const d = await open(P('<w:commentRangeStart w:id="5"/>' + t('Texto comentado') + '<w:commentRangeEnd w:id="5"/>' + cref + t(' y nota') + nref) + P(t('Segundo')) + sect(HDR), more);
    type(d, 0, 5, 'X');
    let s = await save(d);
    has('la nota al final sigue siendo nota al final', s.xml, nref);
    check('comentario literal', await s.part('word/comments.xml'), comments);
    check('comentario una sola vez', [s.xml.split('commentRangeStart').length, s.xml.split('commentRangeEnd').length, s.xml.split('commentReference').length], [2, 2, 2]);
    const r = d.tx('N', () => O.insertNote(d, O.caret({ id: id(d, 1), off: 3 })));
    d.tx('x', () => O.insertText(d, O.caret({ id: r.para, off: 0 }), 'Nota nueva'));
    d.tx('c', () => { d.set(['comments', 'cz'], { by: 'Luis', at: '2026-02-02T00:00:00Z', text: 'Nuevo', done: false, re: [] }); O.setMarks(d, { id: id(d, 1), off: 0 }, { id: id(d, 1), off: 2 }, (m) => PT.marks.with(m, { cm: 'cz' })); });
    d.tx('v', () => O.setMarks(d, { id: id(d, 1), off: 5 }, { id: id(d, 1), off: 7 }, (m) => PT.marks.with(m, { ln: 'https://ejemplo.com/' })));
    d.tx('i', () => O.insertAtom(d, O.caret({ id: id(d, 1), off: 0 }), { k: 'img', src: 'data:image/png;base64,' + PNG, w: 20, h: 20, alt: 'n' }));
    d.tx('h', () => O.insertText(d, O.caret({ id: d.parasOf('hdr')[0], off: 0 }), 'Mi '));
    s = await save(d);
    check('nota nueva', Object.values(s.back.notes).map((n) => R.text(n.blocks[0].runs)).sort(), ['Nota final', 'Nota nueva']);
    check('comentarios', Object.values(s.back.comments).map((c) => c.by + ':' + c.text), ['Ana:Revisar', 'Luis:Nuevo']);
    ok('vínculo nuevo', s.back.block(id(s.back, 1)).runs.some((x) => x.m.ln === 'https://ejemplo.com/'));
    check('imagen nueva', s.back.block(id(s.back, 1)).runs.filter((x) => x.o && x.o.k === 'img').length, 1);
    has('encabezado editado conserva su cuadro', await s.part('word/header1.xml'), box);
    check('encabezado editado', s.back.paraText(s.back.parasOf('hdr')[0]), 'Mi Encabezado');
    d.tx('b', () => d.replace('body', 0, 1, []));
    d.tx('b', () => d.set(['comments', 'c5'], undefined));
    s = await save(d);
    ok('comentario eliminado', !(await s.part('word/comments.xml')).includes('Ana'));
    ok('nota al final eliminada', !(await s.part('word/endnotes.xml')).includes('Nota final'));
  }
  {
    // página, propiedades y control de cambios
    const d = await open(P(t('A')) + sect(HDR));
    d.tx('p', () => d.set(['page', 'orient'], 'landscape'));
    d.tx('m', () => d.set(['meta', 'title'], 'Mi título'));
    d.tx('k', () => d.set('track', true));
    const s = await save(d);
    check('página', [s.back.page.orient, s.back.meta.title, s.back.track], ['landscape', 'Mi título', true]);
    has('columnas y encuadernación al cambiar la página', s.xml, 'w:gutter="100"');
    has('columnas al cambiar la página', s.xml, '<w:cols w:num="2" w:space="708"/>');
  }
  {
    // índice automático
    const toc = P('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + t('Uno 1')) + P(t('Dos 2')) + P('<w:r><w:fldChar w:fldCharType="end"/></w:r>');
    const d = await open(toc + P(t('Uno'), '<w:pStyle w:val="Ttulo1"/>') + sect());
    type(d, 0, 3, '!');
    has('índice intacto', (await save(d)).xml, toc);
    d.tx('b', () => d.replace('body', 0, 1, []));
    const s = await save(d);
    ok('índice eliminado entero', !s.xml.includes('fldChar') && !s.xml.includes('Dos 2'));
  }
  {
    // una fila nueva se guarda como se ve: sin el sombreado de la fila vecina
    const c = (x, pr) => '<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>' + (pr || '') + '</w:tcPr>' + P(t(x)) + '</w:tc>';
    const d = await open('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>' + c('a', '<w:shd w:val="clear" w:fill="D3DFEE"/><w:noWrap/>') + '</w:tr></w:tbl>' + P(t('z')) + sect());
    d.tx('f', () => O.tableOp(d, d.body[0].id, 'rowBelow', { r1: 0, r2: 0, c1: 0, c2: 0 }));
    const s = await save(d), bg = (x) => x.body[0].rows.map((r) => r.cells[0].bg || '');
    check('sombreado de la fila nueva', bg(s.back), bg(d));
    check('la fila nueva conserva lo que no se ve en pantalla', s.xml.split('<w:noWrap/>').length - 1, 2);
  }
  {
    // plantillas y documentos con macros
    const kind = async (from) => {
      const buf = await pack(P(t('A')) + sect()), z = PT.zip.unzip(buf), files = [];
      for (const name of z.names()) files.push({ name, data: name === '[Content_Types].xml' ? (await z.text(name)).replace(WT + 'document.main+xml', from) : await z.bytes(name) });
      const d = await PT.docx.read(await (await PT.zip.zip(files)).arrayBuffer());
      type(d, 0, 1, 'b');
      return [PT.docx.ext(d), /PartName="\/word\/document.xml" ContentType="([^"]+)"/.exec(await (await save(d)).part('[Content_Types].xml'))[1]];
    };
    check('una plantilla se guarda como documento', await kind(WT + 'template.main+xml'), ['docx', WT + 'document.main+xml']);
    const macro = 'application/vnd.ms-word.document.macroEnabled.main+xml';
    check('las macros siguen en un .docm', await kind(macro), ['docm', macro]);
    check('una plantilla con macros se guarda como .docm', await kind('application/vnd.ms-word.template.macroEnabledTemplate.main+xml'), ['docm', macro]);
    check('un documento nuevo es .docx', PT.docx.ext(PT.Doc.blank()), 'docx');
  }
  {
    // lo que Word no puede guardar
    const eq = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>';
    const d = await open(P(t('A') + eq) + sect());
    check('un documento de Word no pierde nada', PT.docx.lossy(d), []);
    d.tx('x', () => { O.insertAtom(d, O.caret({ id: id(d, 0), off: 0 }), { k: 'eq', tex: 'c' }); d.set(['page', 'color'], '#ff0000'); d.set(['page', 'wm'], { text: 'BORRADOR' }); O.insertAtom(d, O.caret({ id: id(d, 0), off: 0 }), { k: 'chip', c: 'cb', v: true }); });
    check('avisa de lo que no se guarda igual', PT.docx.lossy(d), ['la marca de agua', 'el color de página', 'las ecuaciones nuevas (quedan como texto)', 'las fichas inteligentes (quedan como texto)']);
  }
  {
    // documentos que no se deben tocar
    const set = (x) => ({ parts: { 'word/settings.xml': HEAD + '<w:settings ' + NS + '>' + x + '</w:settings>' }, rels: '<Relationship Id="rId8" Type="' + REL + 'settings" Target="settings.xml"/>' });
    const d = await open(P(t('A')) + sect(), set('<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'));
    ok('documento protegido', /proteg/.test(d.origin.locked));
    const f = await open(P(t('A')) + sect(), { parts: { '_xmlsignatures/sig1.xml': '<x/>' } });
    ok('documento firmado', /firma/.test(f.origin.locked));
    ok('documento normal sin bloqueo', !(await open(P(t('A')) + sect())).origin.locked);
    let msg = '';
    try { await PT.docx.read(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].concat(Array(600).fill(0))).buffer); } catch (e) { msg = e.message; }
    ok('contraseña o .doc antiguo', /contraseña/.test(msg));
  }
};
