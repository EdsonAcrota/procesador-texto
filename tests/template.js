/* Plantilla UNI y documentos nuevos que parten de un .docx: lo que no se ve se conserva también al reabrirlos del navegador. */
module.exports = async function (PT, check, ok) {
  const O = PT.ops;
  const text = async (blob, name) => PT.zip.unzip(await blob.arrayBuffer()).text(name);
  const d = await PT.docx.read(PT.templateBytes('uni'));
  const [head, foot] = [d.hdr[0], d.ftr[0]];
  check('solo la línea inferior del encabezado', [head.bd, head.rows[0].cells.map((c) => c.bd)], [null, [{ b: '0.5 solid #000000' }, { b: '0.5 solid #000000' }]]);
  check('encabezado y pie', [PT.docx.kit && head.rows[0].cells[0].blocks[0].runs[0].x, head.rows[0].cells[1].blocks[0].runs[0].o, foot.rows[0].cells[0].blocks[0].runs.map((r) => (r.o ? r.o.f : r.x)), foot.rows[0].cells[1].blocks[0].runs[0].o.f], ['UNIVERSIDAD NACIONAL DE INGENIERÍA', { k: 'fld', f: 'chapter' }, ['title'], 'page']);
  ok('no arrastra datos del informe original', !/XIE|SHIMOZONO|C-704|WAVE/i.test(JSON.stringify(d.toJSON())));
  ok('estilos para empezar', ['title', 'subtitle', 'h1', 'h2', 'caption'].every((k) => d.styles[k]) && d.body.some((b) => b.st === 'h1') && d.body.some((b) => (b.runs || []).some((r) => r.o && r.o.k === 'eq')));
  const nb = PT.Doc.blank();
  nb.tx('t', () => O.insertBlocks(nb, { id: nb.body[0].id, off: 0 }, [PT.blocks.table(1, 2, 200, {})]));
  const tb = (x) => x.body.find((b) => b.t === 'table');
  nb.tx('b', () => O.tableOp(nb, tb(nb).id, 'props', { bd: null }));
  check('una tabla sin bordes sigue sin bordes al reabrirla', tb(PT.Doc.fromJSON(JSON.parse(JSON.stringify(nb.toJSON())))).bd, null);
  ok('el texto se ve justificado como en Word', (d.styles[d.body.find((b) => /^Presenta/.test(d.paraText(b.id))).st].p || {}).al === 'justify');
  // la plantilla trae la parte de comentarios vacía (<w:comments …/>)
  const c = await PT.docx.read(PT.templateBytes('uni'));
  c.tx('c', () => O.addComment(c, { id: c.body[0].id, off: 0 }, { id: c.body[0].id, off: 5 }, 'Revisar'));
  check('comentar un documento con la lista de comentarios vacía', Object.values((await PT.docx.read(await (await PT.docx.write(c)).arrayBuffer())).comments).map((x) => x.text), ['Revisar']);
  c.tx('f', () => O.tableOp(c, tb(c).id, 'rowBelow', { r1: 0, r2: 0, c1: 0, c2: 0 }));
  check('la fila añadida bajo el encabezado no es otro encabezado', tb(await PT.docx.read(await (await PT.docx.write(c)).arrayBuffer())).rows.map((r) => !!r.hd), [true, false, false, false, false]);
  // guardar en el navegador y volver a abrir
  d.tx('a', () => O.insertText(d, O.caret({ id: d.body[0].id, off: 0 }), 'Nuevo '));
  const back = PT.Doc.fromJSON(JSON.parse(JSON.stringify(d.toJSON())));
  ok('sin el original no hay de dónde partir', !back.origin);
  check('se recupera el original', await PT.keep.restore(back, PT.keep.pack(d)), true);
  const direct = await PT.docx.write(d), later = await PT.docx.write(back);
  for (const part of ['word/document.xml', 'word/header1.xml', 'word/footer1.xml', 'word/styles.xml']) check('igual tras reabrir: ' + part, await text(later, part), await text(direct, part));
  ok('conserva el campo del capítulo', (await text(later, 'word/header1.xml')).includes('STYLEREF 1'));
  check('un original que no corresponde se descarta', await PT.keep.restore(PT.Doc.fromJSON(d.toJSON()), Object.assign({}, PT.keep.pack(d), { ids: 'x' })), false);
};
