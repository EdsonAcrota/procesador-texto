/* Guardar sobre el .docx que se abrió. En vez de escribir el documento de cero, se parte del archivo original y se
   cambian solo los párrafos, celdas, estilos o partes que se editaron. Así se conserva también lo que el editor no
   muestra: cuadros de texto, gráficos, secciones, tabulaciones, estilos de tabla, campos, controles de contenido…

   Al abrir, docx.js anota de qué elemento del XML sale cada bloque (src.items) y attach() guarda una copia de cómo era.
   Al guardar, Writer compara cada bloque con esa copia: si es igual copia su XML tal cual; si no, conserva el principio
   y el final que no cambiaron y vuelve a escribir solo lo de en medio. */
(function (root) {
  'use strict';
  const PT = root.PT, X = PT.xml, R = PT.runs, M = PT.marks, P = PT.para, O = PT.ops, K = PT.docx.kit;
  const STORIES = { hdr: ['header', 'default'], ftr: ['footer', 'default'], hdr1: ['header', 'first'], ftr1: ['footer', 'first'] };

  // orden que exige el formato para los elementos hijos
  const PPR = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ');
  const TCPR = 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange'.split(' ');
  const TBLPR = 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange'.split(' ');
  const SECT = 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split(' ');
  const STYLE = 'name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr'.split(' ');
  // lo que va delante de estos elementos en settings.xml
  const BEFORE_TRACK = 'writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView'.split(' ');
  const AFTER_VARS = 'rsids mathPr attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator docId chartTrackingRefBased'.split(' ');
  // propiedad de Word -> propiedades del modelo que representa
  const PPR_KEYS = { pStyle: ['st'], keepNext: ['kn'], keepLines: ['kl'], pageBreakBefore: ['pb'], framePr: ['dc'], numPr: ['ls', 'ck'], pBdr: ['bdr'], shd: ['bg'], bidi: ['rtl'], spacing: ['spB', 'spA', 'lh', 'lhx'], ind: ['inL', 'inR', 'inF'], jc: ['al'] };
  const PAGE_KEYS = ['w', 'h', 'orient', 'mt', 'mb', 'ml', 'mr', 'hd', 'fd', 'first', 'start', 'lnNum'];

  const same = (a, b) => a === b || JSON.stringify(a == null ? null : a) === JSON.stringify(b == null ? null : b);
  const local = (n) => n.replace(/^.*:/, '');
  const sameAtom = (a, b) => a === b || same(a, b);
  const sameRuns = (a, b) => a === b || (a.length === b.length && a.every((r, i) => r === b[i] || (M.without(r.m, ['src']) === M.without(b[i].m, ['src']) && (r.o ? !!b[i].o && sameAtom(r.o, b[i].o) : r.x === b[i].x))));
  const sameProps = (a, b, skip) => PT.P_KEYS.every((k) => (skip && skip.includes(k)) || same(a[k], b[k]));
  const samePara = (a, b) => sameProps(a, b) && sameRuns(a.runs, b.runs);
  // error que pide no tocar el archivo: el cambio no se puede guardar en él sin estropear algo
  const refuse = (msg) => Object.assign(new Error(msg), { keep: true });

  function copyBlock(b) {
    if (b.t === 'p') return Object.assign({}, b, { runs: b.runs.slice() });
    if (b.t === 'table') return Object.assign({}, b, { cols: b.cols.slice(), rows: b.rows.map((r) => Object.assign({}, r, { cells: r.cells.map((c) => Object.assign({}, c, { blocks: c.blocks.map(copyBlock) })) })) });
    return Object.assign({}, b);
  }

  // ================================================================ al abrir
  function attach(doc, ctx, main) {
    const z = ctx.z, src = main.src, names = z.names();
    const o = (doc.origin = {
      z, main: src.path, parts: ctx.parts, notes: ctx.noteNodes, stories: ctx.stories, locked: '', images: new Map(),
      styles: {}, wordStyles: ctx.styles, lists: {}, comments: ctx.comments, bookmarks: new Map(), sect: null, sections: 0,
      was: { blocks: new Map(), notes: {}, stories: {} },
    });
    for (const k in ctx.styles) { const s = ctx.styles[k]; if (s.ours && !o.styles[s.ours]) o.styles[s.ours] = k; }
    for (const id in doc.lists) { const n = ctx.nums[id.slice(1)], a = n && ctx.abs[n.abs]; o.lists[id] = { num: id.slice(1), checked: !!(a && a.checked), def: PT.clone(doc.lists[id]) }; }
    for (const [name, id] of ctx.bookmarks) if (!o.bookmarks.has(id)) o.bookmarks.set(id, name);
    o.sect = X.kid(X.kid(src.root, 'w:body'), 'w:sectPr');
    o.sections = X.findAll(src.root, 'w:sectPr').length;
    remember(o, doc);
    const settings = partOf(o, /\/settings$/);
    return Promise.all([z.text(settings || ''), z.text('[Content_Types].xml')]).then(([t, types]) => {
      o.macro = /ContentType="application\/vnd\.ms-word\.(document|template)\.macro/i.test(types || '');
      const set = t ? X.root(X.parse(t)) : null, prot = X.kid(set, 'w:documentProtection');
      if (names.some((n) => /^_xmlsignatures\//i.test(n))) o.locked = 'El documento tiene una firma digital, que dejaría de ser válida al cambiarlo.';
      else if (X.kid(set, 'w:writeProtection') || (prot && /^(1|true|on)$/i.test(X.attr(prot, 'w:enforcement') || ''))) o.locked = 'El documento está protegido contra cambios en Word.';
      else if (!/^<w:document\s/.test(src.text.slice(src.root.s)) || !openTag(src).includes('xmlns:w="' + K.W_NS + '"')) o.locked = 'El documento usa una variante del formato de Word que no se puede cambiar sin convertirla.';
    });
  }
  function remember(o, doc) {
    const w = o.was;
    const add = (list) => list.map((b) => {
      const c = copyBlock(b);
      const walk = (x) => { w.blocks.set(x.id, x); if (x.t === 'table') for (const r of x.rows) for (const cell of r.cells) cell.blocks.forEach(walk); };
      walk(c);
      return c;
    });
    for (const s of ['body', 'hdr', 'ftr', 'hdr1', 'ftr1']) w.stories[s] = add(doc[s]);
    for (const id in doc.notes) w.notes[id] = add(doc.notes[id].blocks);
    for (const k of ['meta', 'page', 'styles', 'comments', 'track']) w[k] = PT.clone(doc[k]);
  }
  const openTag = (part) => part.text.slice(part.root.s, part.root.i);
  function partOf(o, re) {
    const p = o.parts[o.main], r = Object.values(p.rels).find((x) => re.test(x.type) && x.mode !== 'External');
    return r ? K.joinPath(p.dir, r.target) : null;
  }

  // ================================================================ al guardar
  // contexto de escritura que respeta los identificadores del archivo original
  class KeepCtx extends K.WCtx {
    constructor(w) {
      super(w.doc);
      this.w = w;
      this.docPr = 1000000; this.revId = 1000000; this.nextComment = 0;
      for (const n of w.o.comments.keys()) this.nextComment = Math.max(this.nextComment, +n + 1 || 0);
      // solo se marcan los comentarios nuevos: las marcas de los que ya estaban siguen en su sitio
      this.cmIds = new Map(); this.cmStart = new Map(); this.cmEnd = new Map();
      const put = (map, at, n) => { const k = at.id + ':' + at.off; if (!map.has(k)) map.set(k, []); map.get(k).push(n); };
      for (const [id, r] of O.commentRanges(w.doc)) {
        if (!w.doc.comments[id] || w.o.was.comments[id]) continue;
        const n = this.nextComment++;
        this.cmIds.set(id, n);
        put(this.cmStart, r.from, n); put(this.cmEnd, r.to, n);
      }
      // comentarios que siguen en el texto pero perdieron su referencia (por ejemplo, al unir su párrafo con otro)
      const homes = new Map();
      if (w.revive.size) O.eachPara(w.doc, (p) => {
        let pos = 0;
        for (const x of p.runs) {
          for (const id of (x.m.cm || '').split(' ')) if (w.revive.has(id)) {
            const old = w.o.was.blocks.get(p.id), moved = !old || !samePara(old, p), h = homes.get(id);
            if (!h || (moved && !h.moved)) homes.set(id, { p, moved, a: pos, b: pos + R.rlen(x) }); else if (h.p === p) h.b = pos + R.rlen(x);
          }
          pos += R.rlen(x);
        }
      });
      for (const [id, h] of homes) {
        const n = this.nextComment++;
        this.cmIds.set(id, n);
        if (h.moved) { put(this.cmStart, { id: h.p.id, off: h.a }, n); put(this.cmEnd, { id: h.p.id, off: h.b }, n); } else w.wrap.set(h.p.id, n);
      }
      this.bookmarks = { get: (id) => w.bookmark(id) };
      this.images = { get: (src) => { const im = w.o.images.get(src); if (im === undefined) w.missing.add(src); return im; } };
      this.block = (b) => w.render(b);
    }
    rel(part, type, target, external) { return this.w.rel(type, target, external); }
    sid(id) { return this.w.styleId(id); }
    extraStyle(id) { return this.w.extraStyle(id); }
    rPr(m) { return this.w.keptRPr(m); }
    keptAtom(r) { return r.m.ln || r.m.ins || r.m.del ? null : this.w.atoms().get(r.o) || null; }
    noteRef(id, rPr) { return this.w.noteRef(id, rPr); }
    mediaName(ext) { return this.w.mediaName(ext); }
    numId(p) {
      const def = this.doc.lists[p.ls.id];
      if (!def) return null;
      const old = this.w.o.lists[p.ls.id];
      if (old && same(old.def, def) && (def.k !== 'check' || !!p.ck === old.checked)) return old.num;
      return super.numId(p) + this.w.maxNum;
    }
  }

  class Writer {
    constructor(doc, marks, revive) {
      this.doc = doc; this.o = doc.origin; this.was = this.o.was;
      this.src = this.o.src; // textos de las partes que se pueden cambiar
      this.out = new Map(); this.media = []; this.missing = new Set();
      this.rels = new Map(); this.types = []; this.newStyles = new Map(); this.newNotes = new Map(); this.marks = marks || new Set();
      this.maxNum = Math.max(0, ...X.kids(this.src.numbering && this.src.numbering.root, 'w:num').map((n) => +X.attr(n, 'w:numId') || 0));
      this.maxNote = Math.max(0, ...X.kids(this.src.footnotes && this.src.footnotes.root, 'w:footnote').map((n) => +X.attr(n, 'w:id') || 0));
      this.newMarks = new Set(); this.pieces = new Set(); this.revive = revive || new Set(); this.wrap = new Map(); this.orphans = new Set();
      this.stay = new Set(); this.sectOf = new Map(); // bloques que siguen en su sitio y párrafos que se quedan con un salto de sección
      this.ctx = new KeepCtx(this);
    }
    raw(n) { return this.part.text.slice(n.s, n.e); }

    // ------------------------------------------------------------ relaciones, imágenes, estilos y marcadores
    rel(type, target, external) {
      const path = this.part.path;
      let r = this.rels.get(path);
      if (!r) this.rels.set(path, (r = { added: [], n: 1 }));
      const had = Object.keys(this.part.rels || {}).find((id) => { const x = this.part.rels[id]; return x.type === type && x.target === target && (x.mode === 'External') === !!external; });
      if (had) return had;
      const found = r.added.find((x) => x.type === type && x.target === target);
      if (found) return found.id;
      let id;
      do id = 'rIdE' + r.n++; while (this.part.rels && this.part.rels[id]);
      r.added.push({ id, type, target, external });
      return id;
    }
    mediaName(ext) {
      const dir = this.o.parts[this.o.main].dir + 'media/';
      let n = this.ctx.media.length + 1, name;
      do name = 'imagen' + n++ + '.' + ext; while (this.o.z.has(dir + name) || this.ctx.media.some((m) => m.name === name));
      return name;
    }
    findStyle(name) {
      const n = name.toLowerCase();
      for (const k in this.o.wordStyles) if (String(this.o.wordStyles[k].name).toLowerCase() === n) return k;
      return null;
    }
    freeStyleId(id) { let k = id, n = 2; while (this.o.wordStyles[k] || [...this.newStyles.values()].some((s) => s.id === k)) k = id + n++; return k; }
    styleId(id) {
      const had = this.o.styles[id];
      if (had) return had;
      if (this.newStyles.has(id)) return this.newStyles.get(id).id;
      const s = { id: this.freeStyleId(K.styleIdOf(id)) };
      this.newStyles.set(id, s);
      s.xml = K.styleXml(this.doc, id, (x) => (x === 'normal' ? this.o.styles.normal || 'Normal' : this.styleId(x)));
      return s.id;
    }
    // estilos auxiliares (vínculo, llamada de nota…): los del documento si existen, aunque tengan otro identificador
    extraStyle(id) {
      const xml = K.EXTRA_STYLES[id], name = /<w:name w:val="([^"]+)"/.exec(xml)[1], had = this.findStyle(name);
      if (had) return had;
      const key = '*' + id;
      if (this.newStyles.has(key)) return this.newStyles.get(key).id;
      const s = { id: this.freeStyleId(id) };
      this.newStyles.set(key, s);
      s.xml = xml.replace('w:styleId="' + id + '"', 'w:styleId="' + s.id + '"').replace(/<w:(basedOn|next) w:val="(\w+)"\/>/g, (x, tag, ref) => {
        const to = ref === 'Normal' ? this.o.styles.normal : ref === 'Heading1' ? this.styleId('h1') : this.findStyle('Default Paragraph Font');
        return to ? '<w:' + tag + ' w:val="' + to + '"/>' : '';
      });
      return s.id;
    }
    bookmark(id) {
      if (!this.doc.block(id)) return null;
      if (this.o.bookmarks.has(id)) return { name: this.o.bookmarks.get(id) };
      if (!this.marks.has(id)) this.newMarks.add(id);
      return { name: '_pt' + id.replace(/\W/g, '').slice(0, 30) };
    }
    bookmarkXml(id) {
      if (!this.marks.has(id)) return '';
      const n = this.ctx.revId++;
      return '<w:bookmarkStart w:id="' + n + '" w:name="' + this.bookmark(id).name + '"/><w:bookmarkEnd w:id="' + n + '"/>';
    }
    noteRef(id, rPr) {
      if (this.inNotes) return '';
      const had = this.o.notes.has(id), end = had && id[0] === 'e';
      let n = had ? id.slice(1) : this.newNotes.get(id);
      if (n == null) this.newNotes.set(id, (n = ++this.maxNote));
      return '<w:r>' + rPr + '<w:' + (end ? 'endnote' : 'footnote') + 'Reference w:id="' + n + '"/></w:r>';
    }

    // ------------------------------------------------------------ formato e imágenes que se reutilizan
    // tramos del original: formato exacto (idioma, fuentes por alfabeto, estilo de carácter…) según el formato que se ve
    keptRPr(m) {
      const it = this.near;
      if (!it) return null;
      if (!it.formats) {
        it.formats = new Map();
        const old = this.was.blocks.get(it.ids[0]);
        if (this.unitsOk(it, old)) for (const { from, rPr } of it.rprs) {
          const at = R.at(old.runs, from), xml = rPr ? this.raw(rPr) : '';
          if (!at || at.run.o || /<w:(vanish|webHidden|specVanish)\b/.test(xml)) continue;
          const k = this.formatKey(at.run.m);
          if (!it.formats.has(k)) it.formats.set(k, xml.replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/g, '').replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*\/>/g, ''));
        }
      }
      const v = it.formats.get(this.formatKey(m));
      return v == null ? null : v;
    }
    formatKey(m) { return (m.ln ? 'v' : '') + JSON.stringify(M.without(m, ['ln', 'cm', 'ins', 'del', 'src'])); }
    // objetos (imágenes, campos, ecuaciones…) que se pueden copiar tal cual aunque cambie el texto de alrededor
    atoms() {
      if (this.part.atoms) return this.part.atoms;
      const map = (this.part.atoms = new Map());
      for (const it of new Set(this.part.items.values())) {
        const old = it.kind === 'p' && this.was.blocks.get(it.ids[0]);
        if (!old || !this.unitsOk(it, old)) continue;
        for (const u of it.units) {
          if (u.len !== 1 || /^w:(ins|del|hyperlink|moveTo|moveFrom)$/.test(u.n) || it.lost.some((l) => l.s >= u.s && l.e <= u.e)) continue;
          const at = R.at(old.runs, u.from);
          if (at && at.run.o) map.set(at.run.o, this.raw(u));
        }
      }
      return map;
    }
    unitsOk(it, old) { return it.ids.length === 1 && old && old.t === 'p' && it.units.reduce((n, u) => n + u.len, 0) === R.len(old.runs); }

    // ------------------------------------------------------------ listas de bloques
    item(id) { return this.part.items.get(id) || null; }
    // cambios [{s, e, x}] para que los bloques que estaban (old) pasen a ser los nuevos (now); at: dónde escribir si no queda ninguno
    mergeList(old, now, at) {
      const items = [], where = new Map();
      for (const b of old) {
        const it = this.item(b.id);
        if (!it) continue;
        if (items[items.length - 1] !== it) items.push(it);
        where.set(b.id, (items.length - 1) * 1000 + it.ids.indexOf(b.id));
      }
      const stay = increasing(now.map((b) => (where.has(b.id) ? where.get(b.id) : null)));
      now.forEach((b, i) => { if (stay[i]) this.stay.add(b.id); });
      // Lo que se añadió entre el final de una sección y la siguiente pertenece a la primera: el salto pasa al último.
      const extraSect = new Map();
      for (let i = 0, it = null, last = null; i <= now.length; i++) {
        if (i < now.length && !stay[i]) { last = now[i]; if (this.item(last.id) && this.item(last.id).sect) this.sectOf.set(last.id, ''); continue; }
        if (it && it.sect && last) {
          this.sectOf.set(it.ids[it.ids.length - 1], '');
          if (last.t === 'p') this.sectOf.set(last.id, this.raw(it.sect)); else extraSect.set(it, '<w:p><w:pPr>' + this.raw(it.sect) + '</w:pPr></w:p>');
        }
        last = null;
        if (i < now.length) it = this.item(now[i].id);
      }
      const slots = new Map(), edits = [];
      let head = '', cur = null;
      this.donor = null;
      for (let i = 0; i < now.length; i++) {
        const b = now[i], it = stay[i] ? this.item(b.id) : null;
        if (!it) {
          // párrafo que añadió el lector (por ejemplo, tras una tabla final) y sigue vacío
          if (!this.item(b.id) && this.was.blocks.has(b.id) && b.t === 'p' && samePara(b, this.was.blocks.get(b.id))) continue;
          const x = this.render(b);
          if (cur) slots.get(cur)[cur.kind === 'toc' ? 'after' : 'own'] += x; else head += x;
          continue;
        }
        cur = it;
        if (!slots.has(it)) slots.set(it, { own: '', after: '' });
        const slot = slots.get(it), n = it.ids.length;
        // un párrafo repartido en varios bloques (saltos de página en medio) se copia entero o se vuelve a escribir
        if (n > 1 && it.ids[0] === b.id && it.ids.every((id, k) => now[i + k] && now[i + k].id === id && stay[i + k] && !this.changed(now[i + k]))) {
          slot.own += this.raw(it.nodes[0]);
          i += n - 1;
        } else slot.own += this.render(b);
      }
      const moved = new Set(now.map((b, i) => (stay[i] ? null : this.item(b.id))).filter(Boolean));
      items.forEach((it, k) => {
        const slot = slots.get(it), first = it.nodes[0], last = it.nodes[it.nodes.length - 1];
        if (k === 0 && head) edits.push({ s: first.s, e: first.s, x: head });
        if (slot) {
          slot.own += extraSect.get(it) || '';
          if (slot.own !== this.raw(first) || it.nodes.length > 1) {
            if (it.kind === 'toc') { if (slot.own !== KEEP) this.replaceToc(it, slot.own, edits); } else edits.push({ s: first.s, e: first.e, x: slot.own });
          }
          if (slot.after) edits.push({ s: last.e, e: last.e, x: slot.after });
        } else if (it.kind === 'toc') this.replaceToc(it, '', edits);
        else edits.push({ s: first.s, e: first.e, x: this.leftover(it, moved.has(it)) });
      });
      if (!items.length && head) edits.push({ s: at, e: at, x: head });
      return edits;
    }
    replaceToc(it, x, edits) {
      if (it.shared) throw refuse('El índice comparte párrafo con otro texto y no se puede cambiar aquí sin dañarlo. Cámbialo en Word o usa «Guardar como…».');
      it.nodes.forEach((n, i) => edits.push({ s: n.s, e: n.e, x: i ? '' : x }));
    }
    // lo que no se veía de un bloque eliminado: objetos sin mostrar y el salto de sección
    leftover(it, moved) {
      if (moved && !it.sect) return '';
      if (it.kind !== 'p') { const lost = this.lostIn(it.nodes[0]); return lost ? '<w:p>' + lost + '</w:p>' : ''; }
      const x = moved ? '' : this.hidden(it, it.units);
      if (!x && !it.sect) return '';
      return '<w:p>' + (it.sect ? '<w:pPr>' + this.raw(it.sect) + '</w:pPr>' : '') + x + '</w:p>';
    }
    lostIn(node) {
      const out = new Set();
      for (const it of this.part.items.values()) if (it.kind === 'p' && it.nodes[0].s >= node.s && it.nodes[0].e <= node.e) for (const l of it.lost) out.add('<w:r>' + this.raw(l) + '</w:r>');
      return [...out].join('');
    }
    hidden(it, units) {
      let x = '';
      for (const u of units) {
        const lost = it.lost.filter((l) => l.s >= u.s && l.e <= u.e);
        if (lost.length) x += lost.map((l) => '<w:r>' + this.raw(l) + '</w:r>').join('');
        else if (it.crosses && !u.len && /<w:(fldChar|instrText)\b/.test(this.raw(u))) x += this.raw(u);
      }
      return x;
    }
    splice(s, e, edits) {
      const t = this.part.text;
      let out = '', at = s;
      for (const d of edits.map((x, i) => ({ x, i })).sort((a, b) => a.x.s - b.x.s || a.x.e - b.x.e || a.i - b.i).map((x) => x.x)) { out += t.slice(at, d.s) + d.x; at = d.e; }
      return out + t.slice(at, e);
    }

    // ------------------------------------------------------------ bloques
    changed(b) {
      const old = this.was.blocks.get(b.id), it = this.item(b.id);
      return !old || !it || !samePara(old, b) || this.marks.has(b.id) || this.wrap.has(b.id) || this.sectOf.has(b.id) || this.listChanged(b) || this.pageBreak(it, b) !== this.pageBreakWas(it, old) || (this.lends(it) && !this.staysBreak(it));
    }
    render(b) {
      const it = this.item(b.id), old = this.was.blocks.get(b.id);
      if (it && old && old.t === b.t) {
        if (b.t === 'p' && it.kind === 'p') { this.donor = { it, old, now: b }; return this.para(it, old, b); }
        if (b.t === 'table') { const x = this.table(it, old, b); this.donor = null; return x; }
        if (b.t === 'hr') return this.raw(it.nodes[0]);
        if (b.t === 'toc' && same(old, b)) return KEEP;
      }
      if (b.t === 'p') return this.newPara(b);
      this.near = null;
      const x = K.blockXml(this.ctx, this.part.path, b);
      this.donor = null;
      return x;
    }
    runs(near, p) { this.near = near; const x = K.runsXml(this.ctx, this.part.path, p); this.near = null; return x; }
    newPara(b) {
      // al partir un párrafo, la parte nueva hereda lo que tenía el original y no se ve (tabulaciones, idioma…)
      const d = this.donor, like = d && sameProps(d.now, b, ['pb', 'ck', 'pm', 'dc']) ? d : null;
      const pPr = like ? this.pPr(like.it, like.old, b, !!b.pb, true) : K.pPrXml(this.ctx, b);
      const sect = this.sectOf.get(b.id) || '', whole = sect ? (pPr || '<w:pPr></w:pPr>').replace(/<\/w:pPr>$/, () => sect + '</w:pPr>') : pPr;
      return '<w:p>' + whole + this.bookmarkXml(b.id) + this.runs(d ? d.it : null, b) + '</w:p>';
    }
    listChanged(b) { const l = b.ls && this.o.lists[b.ls.id]; return !!l && !same(l.def, this.doc.lists[b.ls.id]); }
    // Un salto de página al final de un párrafo se muestra como propiedad del siguiente: solo uno de los dos lo escribe.
    lends(it) { return !!it.borrower && !it.sect && this.was.blocks.has(it.borrower); }
    staysBreak(it) {
      const b = this.doc.block(it.borrower), last = this.doc.block(it.ids[it.ids.length - 1]);
      if (!b || !b.pb || !last || this.doc.storyOf(b.id) !== this.doc.storyOf(last.id) || this.doc.ord(b.id) !== this.doc.ord(last.id) + 1) return false;
      return it.ids.length === 1 || it.ids.every((id, k) => { const x = this.doc.block(id); return x && samePara(x, this.was.blocks.get(id)) && this.doc.ord(id) === this.doc.ord(it.ids[0]) + k; });
    }
    pageBreak(it, b) {
      const l = it.ids[0] === b.id ? it.lentBy : null; // en un párrafo repartido, solo el primer trozo
      return !!b.pb && !(l && (l.sect ? this.stay.has(b.id) : !l.ids.length || this.staysBreak(l)));
    }
    pageBreakWas(it, old) { return !!old.pb && !(it.ids[0] === old.id && it.lentBy); }

    para(it, old, b) {
      const many = it.ids.length > 1;
      if (!many && !this.changed(b)) return this.raw(it.nodes[0]);
      const node = it.nodes[0], t = this.part.text;
      const open = node.i === node.j && node.e === node.i ? t.slice(node.s, node.e).replace(/\s*\/>$/, '>') : t.slice(node.s, node.i);
      const drop = this.lends(it) && !this.staysBreak(it), isBreak = (u) => /<w:br\b[^>]*w:type="page"/.test(this.raw(u));
      let units = it.units, before = '', after = '', mid = { runs: b.runs, off: 0 }, gone = many && this.pieces.has(it) ? [] : units;
      if (many) this.pieces.add(it);
      if (this.unitsOk(it, old)) {
        const x = cells(old.runs), y = cells(b.runs), n = Math.min(x.length, y.length);
        const eq = (p, q) => p.m === q.m && (p.o ? !!q.o && sameAtom(p.o, q.o) : p.x === q.x);
        let head = 0, tail = 0;
        while (head < n && eq(x[head], y[head])) head++;
        while (tail < n - head && eq(x[x.length - 1 - tail], y[y.length - 1 - tail])) tail++;
        let i = 0, j = units.length;
        const bad = (u) => drop && isBreak(u);
        // lo que se escribe al final va delante del salto de página, no detrás
        while (i < j && units[i].from + units[i].len <= head && !(isBreak(units[i]) && units[i].from + units[i].len === head)) i++;
        while (j > i && units[j - 1].from >= x.length - tail && !(bad(units[j - 1]) && units[j - 1].len)) j--;
        // lo escrito a continuación de un tramo con el mismo formato se une a él
        const from = i ? units[i - 1].from + units[i - 1].len : 0;
        if (i && from < y.length - (x.length - (j < units.length ? units[j].from : x.length)) && units[i - 1].len && y[from].x && x[from - 1].x && y[from].m === x[from - 1].m && /^<w:r(\s[^>]*)?>(<w:rPr>((?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:t(\s[^>]*)?>[^<]*<\/w:t><\/w:r>$/.test(this.raw(units[i - 1]))) i--;
        const a = i ? units[i - 1].from + units[i - 1].len : 0, z = j < units.length ? units[j].from : x.length;
        const keep = (list) => list.filter((u) => !bad(u)).map((u) => this.raw(u)).join('');
        before = keep(units.slice(0, i)); after = keep(units.slice(j));
        mid = { runs: R.slice(b.runs, a, y.length - (x.length - z)), off: a };
        gone = units.slice(i, j);
      }
      // de la zona que se vuelve a escribir se conserva lo que no ocupa sitio en el texto (marcadores, comentarios…)
      const firstText = gone.findIndex((u) => u.len);
      let lead = '', trail = '';
      gone.forEach((u, k) => {
        if (u.len) { trail += this.hidden(it, [u]); return; }
        if (drop && isBreak(u)) return;
        if (firstText < 0 || k < firstText || /Start$/.test(u.n)) lead += this.raw(u); else trail += this.raw(u);
      });
      if (!drop && this.lends(it) && gone.some((u) => u.len && isBreak(u))) trail += '<w:r><w:br w:type="page"/></w:r>';
      if (this.wrap.has(b.id)) {
        const n = this.wrap.get(b.id);
        before = '<w:commentRangeStart w:id="' + n + '"/>' + before;
        after += '<w:commentRangeEnd w:id="' + n + '"/><w:r><w:commentReference w:id="' + n + '"/></w:r>';
      }
      // el salto de sección va en el último trozo que quede
      const early = many && it.ids.slice(it.ids.indexOf(b.id) + 1).some((id) => this.doc.block(id));
      const done = open + this.pPr(it, old, b, this.pageBreak(it, b), false, early) + this.bookmarkXml(b.id) + before + lead + this.runs(it, { id: b.id, runs: mid.runs, off: mid.off }) + trail + after + '</w:p>';
      return PT.math.alone(b) && PT.math.alone(old) && !same(old.al, b.al) ? done.replace(/(<m:oMathPara>)(<m:oMathParaPr>[\s\S]*?<\/m:oMathParaPr>|<m:oMathParaPr\/>)?/, () => '<m:oMathPara>' + K.mathParaPr(this.doc, b)) : done;
    }
    // propiedades del párrafo: las que no cambiaron se copian del original
    pPr(it, old, b, pb, fresh, noSect) {
      const have = childMap(X.kid(it.nodes[0], 'w:pPr'), (n) => this.raw(n));
      const restyled = !same(old.st, b.st), relist = restyled || !same(old.ls, b.ls) || !same(old.ck, b.ck) || this.listChanged(b);
      const now = Object.assign({}, b, { pb: pb || null, ls: relist ? b.ls : null, runs: [] });
      const made = childMap(X.root(X.parse(K.pPrXml(this.ctx, now) || '<w:pPr/>')), null, K.pPrXml(this.ctx, now));
      if (relist && !b.ls && old.ls && it.styleNum && !restyled) made.numPr = '<w:numPr><w:numId w:val="0"/></w:numPr>';
      const out = Object.assign({}, have);
      for (const tag in PPR_KEYS) {
        const moved = tag === 'numPr' ? relist : tag === 'pageBreakBefore' ? !!X.on(X.kid(it.nodes[0], 'w:pPr'), 'w:pageBreakBefore') !== !!pb : restyled || (tag === 'ind' && relist) || PPR_KEYS[tag].some((k) => !same(old[k], b[k]));
        if (moved || (tag === 'framePr' && fresh)) out[tag] = made[tag] || '';
      }
      if (b.pm && !same(old.pm, b.pm)) out.rPr = made.rPr || '';
      if (fresh) { out.sectPr = ''; out.pPrChange = ''; if (out.rPr) out.rPr = out.rPr.replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/g, '').replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*\/>/g, ''); }
      if (!fresh && (noSect || this.sectOf.has(b.id))) out.sectPr = noSect ? '' : this.sectOf.get(b.id);
      const s = join(out, PPR);
      return s ? '<w:pPr>' + s + '</w:pPr>' : '';
    }

    // ------------------------------------------------------------ tablas
    table(it, old, t) {
      const node = it.nodes[0], raw = (n) => this.raw(n);
      const shape = (x) => x.rows.map((r) => r.cells.map((c) => (c.mh ? 1 : 0) + (c.mv ? 2 : 0)));
      const oldRows = new Map(old.rows.map((r) => [r.id, r])), oldCells = new Map();
      for (const r of old.rows) for (const c of r.cells) oldCells.set(c.id, c);
      const cols = !same(old.cols, t.cols), border = !same(old.bd, t.bd);
      const known = t.rows.filter((r) => oldRows.has(r.id));
      // las filas que siguen conservan sus celdas: basta con cambiar el contenido
      const steady = !cols && known.every((r) => { const o = oldRows.get(r.id); return o.cells.length === r.cells.length && o.cells.every((c, i) => c.id === r.cells[i].id); });
      const wasShape = new Map(old.rows.map((r, i) => [r.id, shape(old)[i]])), oldAt = new Map(old.rows.map((r, i) => [r.id, i]));

      const cell = (r, c, like, likeWas) => {
        const x = t.rows[r].cells[c], was = oldCells.get(x.id), tc = it.cells.get(x.id) || null;
        const made = childMap(X.root(X.parse('<w:tcPr>' + K.tcPrXml(t, r, c) + '</w:tcPr>')), null, '<w:tcPr>' + K.tcPrXml(t, r, c) + '</w:tcPr>');
        const pr = tc ? childMap(X.kid(tc, 'w:tcPr'), raw) : like ? childMap(X.kid(like, 'w:tcPr'), raw) : {};
        const o = tc ? was : like ? likeWas : null, out = Object.assign({}, pr);
        if (!tc && like) { out.cellIns = out.cellDel = out.cellMerge = out.tcPrChange = ''; }
        if (cols || !tc || !steady) { if (cols || !pr.tcW || !same(pr.gridSpan, made.gridSpan)) out.tcW = made.tcW; out.gridSpan = made.gridSpan || ''; out.hMerge = ''; }
        const ro = oldAt.get(t.rows[r].id);
        const mergeWas = tc && ro != null && steady ? childMap(X.root(X.parse('<w:tcPr>' + K.tcPrXml(old, ro, c) + '</w:tcPr>')), null, '<w:tcPr>' + K.tcPrXml(old, ro, c) + '</w:tcPr>').vMerge : null;
        if (mergeWas === null || !same(mergeWas, made.vMerge)) out.vMerge = made.vMerge || '';
        const own = x.mv ? t.rows[O.masterOf(t, r, c).r].cells[O.masterOf(t, r, c).c] : x;
        const before = x.mv && ro != null && steady ? old.rows[O.masterOf(old, ro, c).r].cells[O.masterOf(old, ro, c).c] : o;
        if (border && !own.bd) out.tcBorders = '';
        for (const [k, tag] of [['bd', 'tcBorders'], ['bg', 'shd'], ['va', 'vAlign']]) if (!before || !same(before[k], own[k])) out[tag] = made[tag] || '';
        const tcPr = '<w:tcPr>' + join(out, TCPR) + '</w:tcPr>';
        let body;
        if (x.mv) body = tc && was && was.mv ? this.part.text.slice((X.kid(tc, 'w:tcPr') || { e: tc.i }).e, tc.j) : '<w:p/>';
        else if (tc && was && !was.mv) { const at = (X.kid(tc, 'w:tcPr') || { e: tc.i }).e; body = K.cellEnd(this.splice(at, tc.j, this.mergeList(was.blocks, x.blocks, at))); }
        else { this.donor = null; body = K.cellEnd(x.blocks.map((b) => this.render(b)).join('')); }
        return (tc ? this.part.text.slice(tc.s, tc.i) : '<w:tc>') + tcPr + body + '</w:tc>';
      };
      const rowPr = (tr, row, o, clean) => {
        const trPr = tr && X.kid(tr, 'w:trPr');
        let s = '';
        for (const n of X.kids(trPr)) {
          const k = local(n.n);
          if ((k === 'trHeight' && (!o || !same(o.h, row.h))) || (k === 'tblHeader' && (!o || !same(o.hd, row.hd)))) continue;
          if (clean && /^(gridBefore|gridAfter|wBefore|wAfter)$/.test(k)) continue;
          if (!o && /^(ins|del|trPrChange)$/.test(k)) continue;
          s += raw(n);
        }
        // el historial de cambios de la fila debe quedar al final
        const end = s.search(/<w:(ins|del|trPrChange)\b/), add = (row.h && (!o || !same(o.h, row.h)) ? '<w:trHeight w:val="' + K.twip(row.h) + '"/>' : '') + (row.hd && (!o || !o.hd) ? '<w:tblHeader/>' : '');
        s = end < 0 ? s + add : s.slice(0, end) + add + s.slice(end);
        return s ? '<w:trPr>' + s + '</w:trPr>' : '';
      };
      const row = (r) => {
        const x = t.rows[r], o = oldRows.get(x.id), tr = it.rows.get(x.id) || null;
        if (tr && o && steady) {
          // cambia solo lo que cambió dentro de la fila
          const virtual = x.cells.some((c, i) => !c.mh && !it.cells.has(c.id) && !same(PT.blockJSON({ t: 'table', rows: [{ cells: [c] }] }), PT.blockJSON({ t: 'table', rows: [{ cells: [o.cells[i]] }] })));
          if (!virtual) {
            const edits = [];
            if (!same(o.h, x.h) || !same(o.hd, x.hd)) { const p = X.kid(tr, 'w:trPr'), at = p || { s: rowStart(tr), e: rowStart(tr) }; edits.push({ s: at.s, e: at.e, x: rowPr(tr, x, o) }); }
            const moved = !same(wasShape.get(x.id), shape(t)[r]);
            x.cells.forEach((c, i) => {
              const tc = it.cells.get(c.id);
              if (!tc) return;
              const ro = oldAt.get(x.id), now = K.tcPrXml(t, r, i), was = K.tcPrXml(old, ro, i);
              if (!border && !moved && now === was) {
                if (c.mv) return;
                const at = (X.kid(tc, 'w:tcPr') || { e: tc.i }).e;
                const e = this.mergeList(o.cells[i].blocks, c.blocks, at);
                if (e.length) edits.push({ s: at, e: tc.j, x: K.cellEnd(this.splice(at, tc.j, e)) });
              } else { const xml = cell(r, i); edits.push({ s: tc.s, e: tc.e, x: xml }); }
            });
            return this.splice(tr.s, tr.e, edits);
          }
        }
        // fila nueva: con el aspecto de la fila vecina si tiene las mismas celdas
        const mate = !tr && r > 0 ? t.rows[r - 1] : !tr && t.rows[r + 1] ? t.rows[r + 1] : null, mateTr = mate && it.rows.get(mate.id);
        const like = mateTr && mate.cells.every((c, i) => !!c.mh === !!x.cells[i].mh);
        let s = (tr ? this.part.text.slice(tr.s, tr.i) : '<w:tr>') + rowPr(tr || (like ? mateTr : null), x, tr ? o : like ? { h: x.h ? null : mate.h, hd: x.hd ? null : mate.hd } : null, true);
        x.cells.forEach((c, i) => { if (!c.mh) s += cell(r, i, like ? it.cells.get(mate.cells[i].id) : null, like ? oldCells.get(mate.cells[i].id) : null); });
        return s + '</w:tr>';
      };

      const edits = [], pr = X.kid(node, 'w:tblPr'), grid = X.kid(node, 'w:tblGrid');
      if (border || cols || !same(old.al, t.al) || !same(old.ind, t.ind)) {
        const have = childMap(pr, raw);
        if (border) have.tblBorders = K.tblBordersXml(t.bd);
        if (cols) { have.tblW = '<w:tblW w:w="' + K.twip(t.cols.reduce((s, x) => s + x, 0)) + '" w:type="dxa"/>'; have.tblLayout = '<w:tblLayout w:type="fixed"/>'; }
        if (!same(old.al, t.al)) have.jc = t.al ? '<w:jc w:val="' + t.al + '"/>' : '';
        if (!same(old.ind, t.ind)) have.tblInd = t.ind ? '<w:tblInd w:w="' + K.twip(t.ind) + '" w:type="dxa"/>' : '';
        const at = pr || { s: node.i, e: node.i };
        edits.push({ s: at.s, e: at.e, x: '<w:tblPr>' + join(have, TBLPR) + '</w:tblPr>' });
      }
      if (cols && grid) edits.push({ s: grid.s, e: grid.e, x: '<w:tblGrid>' + t.cols.map((w) => '<w:gridCol w:w="' + K.twip(w) + '"/>').join('') + '</w:tblGrid>' });
      const at = new Map(old.rows.map((r, i) => [r.id, i])), stay = increasing(t.rows.map((r) => (at.has(r.id) ? at.get(r.id) : null)));
      const slot = new Map();
      let head = '', cur = null;
      t.rows.forEach((r, i) => {
        const x = row(i);
        if (stay[i]) { cur = r.id; slot.set(cur, x); } else if (cur) slot.set(cur, slot.get(cur) + x); else head += x;
      });
      let lost = '';
      const ids = new Set(t.rows.map((r) => r.id));
      old.rows.forEach((r, i) => {
        const tr = it.rows.get(r.id);
        if (i === 0 && head) edits.push({ s: tr.s, e: tr.s, x: head });
        const x = slot.has(r.id) ? slot.get(r.id) : '';
        if (!ids.has(r.id)) lost += this.lostIn(tr);
        if (x !== raw(tr)) edits.push({ s: tr.s, e: tr.e, x });
      });
      const breakBefore = t.pb && !old.pb ? '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:after="0"/></w:pPr></w:p>' : '';
      return breakBefore + (lost ? '<w:p>' + lost + '</w:p>' : '') + this.splice(node.s, node.e, edits);
    }

    // ------------------------------------------------------------ partes del paquete
    // aplica los cambios a una parte y añade los espacios de nombres que falten
    commit(part, edits) {
      this.part = part;
      if (!edits.length) return;
      const tag = openTag(part), text = this.splice(0, part.text.length, edits);
      let extra = '';
      for (const m of K.NS.matchAll(/xmlns:(\w+)="[^"]+"/g)) if (!new RegExp('\\sxmlns:' + m[1] + '=').test(tag)) extra += ' ' + m[0];
      const at = part.root.s + /^<[^\s/>]+/.exec(tag)[0].length;
      this.out.set(part.path, extra ? text.slice(0, at) + extra + text.slice(at) : text);
    }
    text(path) { return this.out.has(path) ? this.out.get(path) : (this.o.parts[path] || {}).text; }
    // parte nueva colgada del documento principal
    addPart(name, kind, xml) {
      const main = this.o.parts[this.o.main];
      let n = 1, file = name + '.xml';
      while (this.o.z.has(main.dir + file) || this.out.has(main.dir + file)) file = name + ++n + '.xml';
      this.out.set(main.dir + file, xml);
      this.types.push('<Override PartName="/' + main.dir + file + '" ContentType="' + K.CT + 'wordprocessingml.' + kind + '+xml"/>');
      const was = this.part;
      this.part = main;
      const id = this.rel(K.REL + kind, file);
      this.part = was;
      return { id, path: main.dir + file, dir: main.dir, rels: {} };
    }

    build() {
      const doc = this.doc, o = this.o, main = (this.part = o.parts[o.main]), body = X.kid(main.root, 'w:body');
      const edits = this.mergeList(this.was.stories.body, doc.body, body.i);
      // encabezados y pies
      const refs = [];
      for (const s in STORIES) {
        const old = this.was.stories[s], now = doc[s], path = o.stories[s], part = path && o.parts[path];
        const plain = (list) => list.map(PT.blockJSON);
        if (same(plain(old), plain(now))) { if (part) { const e = this.inPart(part, () => this.mergeList(old, now, part.root.i)); if (e.length) this.commit(part, e); } continue; }
        this.oneSection('el encabezado o el pie');
        if (part) this.commit(part, this.inPart(part, () => { const e = this.mergeList(old, now, part.root.i); if (!now.length && !part.root.c.some((n) => n.n && !old.some((b) => this.item(b.id) && this.item(b.id).nodes.includes(n)))) e.push({ s: part.root.j, e: part.root.j, x: '<w:p/>' }); return e; }));
        else {
          const [kind, type] = STORIES[s], tag = kind === 'header' ? 'w:hdr' : 'w:ftr';
          const added = this.addPart(kind, kind, '');
          const part2 = { path: added.path, text: '', rels: {}, items: new Map(), dir: added.dir };
          const xml = this.inPart(part2, () => { this.donor = null; return now.map((b) => this.render(b)).join(''); });
          this.out.set(added.path, K.XHDR + '<' + tag + ' ' + K.NS + '>' + (K.cellEnd(xml)) + '</' + tag + '>');
          refs.push('<w:' + kind + 'Reference w:type="' + type + '" r:id="' + added.id + '"/>');
        }
        this.part = main;
      }
      edits.push(...this.section(body, refs));
      this.notes();
      this.commit(main, edits);
      this.tidy(main);
      this.comments();
      this.numbering();
      this.styles();
      this.settings();
      this.core();
    }
    inPart(part, fn) { const was = this.part; this.part = part; try { return fn(); } finally { this.part = was; } }
    oneSection(what) {
      if (this.o.sections > 1) throw refuse('Este documento tiene varias secciones y no se puede saber a cuál aplicar el cambio en ' + what + '. Deshaz ese cambio para seguir guardando en el archivo, o usa «Guardar como…».');
    }
    section(body, refs) {
      const pg = this.doc.page, was = this.was.page, moved = PAGE_KEYS.filter((k) => !same(pg[k], was[k]));
      if (!moved.length && !refs.length) return [];
      this.oneSection('la página');
      const node = this.o.sect, d = PT.pageDims(pg), have = childMap(node, (n) => this.raw(n));
      const attrs = (n, set) => { const a = Object.assign({}, n ? n.a : {}, set); return Object.keys(a).filter((k) => a[k] != null).map((k) => ' ' + k + '="' + X.esc(a[k]) + '"').join(''); };
      const any = (...k) => k.some((x) => moved.includes(x)) || !node, tw = K.twip;
      if (refs.length) have.headerReference = (have.headerReference || '') + refs.filter((r) => /headerRef/.test(r)).join('');
      if (refs.length) have.footerReference = (have.footerReference || '') + refs.filter((r) => /footerRef/.test(r)).join('');
      if (any('w', 'h', 'orient')) have.pgSz = '<w:pgSz' + attrs(X.kid(node, 'w:pgSz'), { 'w:w': tw(d.W), 'w:h': tw(d.H), 'w:orient': pg.orient === 'landscape' ? 'landscape' : null, 'w:code': null }) + '/>';
      if (any('mt', 'mb', 'ml', 'mr', 'hd', 'fd')) have.pgMar = '<w:pgMar' + attrs(X.kid(node, 'w:pgMar') || { a: { 'w:gutter': '0' } }, { 'w:top': tw(d.mt), 'w:right': tw(d.mr), 'w:bottom': tw(d.mb), 'w:left': tw(d.ml), 'w:header': tw(d.hd), 'w:footer': tw(d.fd) }) + '/>';
      if (any('first')) have.titlePg = pg.first ? '<w:titlePg/>' : '';
      if (any('start')) have.pgNumType = '<w:pgNumType' + attrs(X.kid(node, 'w:pgNumType'), { 'w:start': pg.start && pg.start !== 1 ? pg.start : null }) + '/>';
      if (any('lnNum')) have.lnNumType = pg.lnNum && pg.lnNum.on ? '<w:lnNumType w:countBy="' + (pg.lnNum.by || 1) + '" w:distance="284" w:restart="' + (pg.lnNum.restart === 'page' ? 'newPage' : 'continuous') + '"/>' : '';
      const xml = (node ? this.part.text.slice(node.s, node.i).replace(/\s*\/>$/, '>') : '<w:sectPr>') + join(have, SECT) + '</w:sectPr>';
      return [node ? { s: node.s, e: node.e, x: xml } : { s: body.j, e: body.j, x: xml }];
    }
    notes() {
      const doc = this.doc, o = this.o, perPart = new Map();
      this.inNotes = true;
      const used = new Set();
      O.eachPara(doc, (p) => { for (const r of p.runs) if (r.o && r.o.k === 'fn') used.add(r.o.id); });
      const usedBefore = new Set();
      for (const b of this.was.blocks.values()) if (b.t === 'p') for (const r of b.runs) if (r.o && r.o.k === 'fn') usedBefore.add(r.o.id);
      for (const [id, { path, node }] of o.notes) {
        const part = o.parts[path], list = perPart.get(part) || [];
        perPart.set(part, list);
        if (usedBefore.has(id) && !used.has(id)) list.push({ s: node.s, e: node.e, x: '' });
        else if (doc.notes[id]) list.push(...this.inPart(part, () => this.mergeList(this.was.notes[id] || [], doc.notes[id].blocks, node.i)));
      }
      const main = this.part;
      if (this.newNotes.size) {
        const part = this.src.footnotes;
        const make = () => { this.donor = null; return [...this.newNotes].map(([id, n]) => K.noteXml(this.ctx, id, n)).join(''); };
        if (part) { const list = perPart.get(part) || []; perPart.set(part, list); list.push({ s: part.root.j, e: part.root.j, x: this.inPart(part, make) }); }
        else {
          const added = this.addPart('footnotes', 'footnotes', '');
          const xml = this.inPart({ path: added.path, text: '', rels: {}, items: new Map(), dir: added.dir }, make);
          this.out.set(added.path, K.XHDR + '<w:footnotes ' + K.NS + '>' + K.NOTE_SEPARATORS + xml + '</w:footnotes>');
        }
      }
      for (const [part, list] of perPart) if (list.length) this.commit(part, list);
      this.part = main;
      this.inNotes = false;
    }
    // tras los cambios: marcadores y comentarios sin pareja, e imágenes que ya nadie usa
    tidy(main) {
      if (!this.out.has(main.path) && !this.removedComments().size) return;
      let t = this.text(main.path);
      const ids = (text, tag) => new Set(Array.from(text.matchAll(new RegExp('<w:' + tag + '\\b[^>]*?w:id="(-?\\d+)"', 'g')), (m) => m[1]));
      const drop = (tag, id) => { t = t.replace(new RegExp('<w:' + tag + '\\b[^>]*?w:id="' + id + '"[^>]*?(?:/>|></w:' + tag + '>)', 'g'), ''); };
      for (const [a, b] of [['bookmarkStart', 'bookmarkEnd'], ['commentRangeStart', 'commentRangeEnd'], ['moveFromRangeStart', 'moveFromRangeEnd'], ['moveToRangeStart', 'moveToRangeEnd'], ['permStart', 'permEnd']]) {
        const A = ids(main.text, a), B = ids(main.text, b), x = ids(t, a), y = ids(t, b);
        for (const id of A) if (B.has(id) && x.has(id) !== y.has(id)) { drop(a, id); drop(b, id); }
      }
      const refs = ids(t, 'commentReference');
      this.goneComments = new Set([...this.removedComments()].concat([...ids(main.text, 'commentReference')].filter((id) => !refs.has(id))));
      const alive = O.commentRanges(this.doc);
      for (const n of this.goneComments) { const id = this.o.comments.get(n); if (alive.has(id) && this.doc.comments[id] && !this.revive.has(id)) this.orphans.add(id); }
      for (const id of this.goneComments) {
        drop('commentRangeStart', id); drop('commentRangeEnd', id);
        t = t.replace(new RegExp('<w:r(?:\\s[^>]*)?>(?:<w:rPr>(?:(?!</w:rPr>)[\\s\\S])*</w:rPr>)?<w:commentReference w:id="' + id + '"\\s*/></w:r>', 'g'), '');
      }
      if (t !== main.text) this.out.set(main.path, t);
      this.deadRels = new Set(Object.keys(main.rels).filter((id) => /\/image$/.test(main.rels[id].type) && main.text.includes('"' + id + '"') && !t.includes('"' + id + '"')));
    }
    removedComments() {
      const out = new Set();
      for (const [n, id] of this.o.comments) if (this.was.comments[id] && !this.doc.comments[id]) out.add(n);
      return out;
    }
    comments() {
      const part = this.src.comments, gone = this.goneComments || new Set(), edits = [], doc = this.doc;
      const fresh = [...this.ctx.cmIds].map(([id, n]) => K.commentXml(this.ctx, doc.comments[id], n)).join('');
      if (!part) {
        if (fresh) this.addPart('comments', 'comments', K.XHDR + '<w:comments ' + K.NS + '>' + fresh + '</w:comments>');
        return;
      }
      const seen = new Set(), goneParas = [], done = new Map();
      for (const n of X.kids(part.root, 'w:comment')) {
        const num = X.attr(n, 'w:id'), id = this.o.comments.get(num), old = this.was.comments[id], now = doc.comments[id];
        const paras = X.kids(n, 'w:p'), paraId = paras.length ? X.attr(paras[paras.length - 1], 'w14:paraId') : null;
        if (gone.has(num)) { edits.push({ s: n.s, e: n.e, x: '' }); if (paraId) goneParas.push(paraId); continue; }
        if (!old || !now || seen.has(id)) continue; // las respuestas de Word van aparte y no cambian
        seen.add(id);
        if (!!old.done !== !!now.done && paraId) done.set(paraId, now.done);
        const was = old.re || [], re = now.re || [];
        if (old.text !== now.text || !same(re.slice(0, was.length), was)) {
          edits.push({ s: n.s, e: n.e, x: this.inPart(part, () => K.commentXml(this.ctx, Object.assign({}, now, { re: re.filter((r) => !was.some((q) => same(q, r))) }), num)) });
        } else if (re.length > was.length) edits.push({ s: n.j, e: n.j, x: re.slice(was.length).map((r) => '<w:p><w:r><w:t xml:space="preserve">' + X.esc((r.by || '') + ': ' + (r.text || '')) + '</w:t></w:r></w:p>').join('') });
      }
      if (fresh) edits.push({ s: part.root.j, e: part.root.j, x: fresh });
      this.commit(part, edits);
      const ext = this.src.commentsExtended;
      if (ext && (goneParas.length || done.size)) {
        const list = [];
        for (const n of X.kids(ext.root)) {
          const id = X.attr(n, 'w15:paraId');
          if (goneParas.includes(id)) list.push({ s: n.s, e: n.e, x: '' });
          else if (done.has(id)) list.push({ s: n.s, e: n.e, x: ext.text.slice(n.s, n.e).replace(/\sw15:done="[^"]*"/, '').replace(/\s*\/?>/, ' w15:done="' + (done.get(id) ? 1 : 0) + '"$&') });
        }
        this.part = ext;
        this.out.set(ext.path, this.splice(0, ext.text.length, list));
      }
    }
    numbering() {
      const defs = this.ctx.numDefs, part = this.src.numbering;
      if (!defs.length) return;
      const kids = part ? X.kids(part.root) : [], base = Math.max(-1, ...kids.filter((n) => n.n === 'w:abstractNum').map((n) => +X.attr(n, 'w:abstractNumId') || 0)) + 1;
      const abs = defs.map((d, i) => K.abstractNumXml(d, base + i)).join('');
      const nums = defs.map((d, i) => '<w:num w:numId="' + (this.maxNum + i + 1) + '"><w:abstractNumId w:val="' + (base + i) + '"/></w:num>').join('');
      if (!part) { this.addPart('numbering', 'numbering', K.XHDR + '<w:numbering ' + K.NS + '>' + abs + nums + '</w:numbering>'); return; }
      const last = (tag) => { const l = kids.filter((n) => n.n === tag); return l.length ? l[l.length - 1].e : null; };
      const tail = kids.find((n) => n.n === 'w:numIdMacAtCleanup'), firstNum = kids.find((n) => n.n === 'w:num');
      const a = last('w:abstractNum') != null ? last('w:abstractNum') : firstNum ? firstNum.s : tail ? tail.s : part.root.j;
      const n = last('w:num') != null ? last('w:num') : tail ? tail.s : part.root.j;
      this.commit(part, a === n ? [{ s: a, e: a, x: abs + nums }] : [{ s: a, e: a, x: abs }, { s: n, e: n, x: nums }]);
    }
    styles() {
      const part = this.src.styles, doc = this.doc, edits = [];
      if (!part) {
        if (this.newStyles.size) this.addPart('styles', 'styles', K.XHDR + '<w:styles ' + K.NS + '>' + [...this.newStyles.values()].map((s) => s.xml).join('') + '</w:styles>');
        return;
      }
      const nodes = new Map(X.kids(part.root, 'w:style').map((n) => [X.attr(n, 'w:styleId'), n]));
      this.part = part;
      for (const id in doc.styles) {
        const old = this.was.styles[id], now = doc.styles[id], node = nodes.get(this.o.styles[id]);
        if (!old || !node || same(old, now)) continue;
        const xml = K.styleXml(doc, id, (x) => this.styleId(x)), made = childMap(X.root(X.parse(xml)), null, xml), have = childMap(node, (n) => this.raw(n));
        if (!same(old.r, now.r)) have.rPr = made.rPr || '';
        for (const [tag, k] of [['name', 'name'], ['basedOn', 'base'], ['next', 'next']]) if (!same(old[k], now[k])) have[tag] = made[tag] || '';
        if (!same(old.p, now.p) || !same(old.lvl, now.lvl)) {
          const mine = childMap(X.kid(node, 'w:pPr'), (n) => this.raw(n)), fresh = made.pPr ? childMap(X.root(X.parse(made.pPr)), null, made.pPr) : {};
          for (const tag in PPR_KEYS) if (PPR_KEYS[tag].some((k) => !same((old.p || {})[k], (now.p || {})[k]))) mine[tag] = fresh[tag] || '';
          if (!same(old.lvl, now.lvl)) mine.outlineLvl = fresh.outlineLvl || '';
          const s = join(mine, PPR);
          have.pPr = s ? '<w:pPr>' + s + '</w:pPr>' : '';
        }
        edits.push({ s: node.i, e: node.j, x: join(have, STYLE) });
      }
      if (!same(this.was.meta.lang, doc.meta.lang) && doc.meta.lang) {
        const rPr = X.find(X.kid(part.root, 'w:docDefaults'), 'w:rPr'), lang = X.kid(rPr, 'w:lang'), x = '<w:lang w:val="' + X.esc(doc.meta.lang) + '"/>';
        if (lang) edits.push({ s: lang.s, e: lang.e, x }); else if (rPr && rPr.j > rPr.i) edits.push({ s: rPr.j, e: rPr.j, x });
      }
      if (this.newStyles.size) edits.push({ s: part.root.j, e: part.root.j, x: [...this.newStyles.values()].map((s) => s.xml).join('') });
      this.commit(part, edits);
    }
    settings() {
      const doc = this.doc, was = this.was, part = this.src.settings, edits = [];
      const vars = !same(doc.meta.vars || {}, was.meta.vars || {}), track = !!doc.track !== !!was.track;
      if (!vars && !track) return;
      const list = Object.keys(doc.meta.vars || {}).filter((k) => k);
      const varsXml = list.length ? '<w:docVars>' + list.map((k) => '<w:docVar w:name="' + X.esc(k) + '" w:val="' + X.esc(String(doc.meta.vars[k] == null ? '' : doc.meta.vars[k])) + '"/>').join('') + '</w:docVars>' : '';
      if (!part) { this.addPart('settings', 'settings', K.XHDR + '<w:settings ' + K.NS + '>' + (doc.track ? '<w:trackRevisions/>' : '') + varsXml + '</w:settings>'); return; }
      const kids = X.kids(part.root), had = (n) => X.kid(part.root, n);
      if (track) {
        const n = had('w:trackRevisions'), last = kids.filter((k) => BEFORE_TRACK.includes(local(k.n))).pop(), at = last ? last.e : part.root.i;
        edits.push(n ? { s: n.s, e: n.e, x: doc.track ? '<w:trackRevisions/>' : '' } : { s: at, e: at, x: doc.track ? '<w:trackRevisions/>' : '' });
      }
      if (vars) {
        const n = had('w:docVars'), next = kids.find((k) => AFTER_VARS.includes(local(k.n))), at = next ? next.s : part.root.j;
        edits.push(n ? { s: n.s, e: n.e, x: varsXml } : { s: at, e: at, x: varsXml });
      }
      this.commit(part, edits);
    }
    core() {
      const m = this.doc.meta, was = this.was.meta, part = this.src.core;
      const moved = ['title', 'author', 'subject', 'keywords'].some((k) => (m[k] || '') !== (was[k] || ''));
      if (!part && !moved) return;
      let t = part ? part.text : K.XHDR + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"></cp:coreProperties>';
      const put = (tag, value) => {
        const x = '<' + tag + '>' + X.esc(value || '') + '</' + tag + '>', re = new RegExp('<' + tag + '(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</' + tag + '>)');
        t = re.test(t) ? t.replace(re, () => x) : t.replace(/<\/cp:coreProperties>\s*$/, () => x + '</cp:coreProperties>');
      };
      for (const [k, tag] of [['title', 'dc:title'], ['author', 'dc:creator'], ['subject', 'dc:subject'], ['keywords', 'cp:keywords']]) if ((m[k] || '') !== (was[k] || '')) put(tag, m[k]);
      if (!part) {
        this.out.set('docProps/core.xml', t);
        this.types.push('<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>');
        this.rels.set('', { added: [{ id: 'rIdE1', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' }] });
        return;
      }
      if (this.out.size || t !== part.text) t = t.replace(/(<dcterms:modified\b[^>]*>)[^<]*/, (x, a) => a + K.isoW());
      if (t !== part.text) this.out.set(part.path, t);
    }
    // paquete final: lo que no cambió se copia sin volver a comprimir
    files() {
      const o = this.o, z = o.z, main = o.parts[o.main], drop = new Set();
      const relPath = (p) => p.replace(/([^/]*)$/, '_rels/$1.rels');
      const texts = new Map(this.out);
      const dead = this.deadRels || new Set();
      if (dead.size && !this.rels.has(main.path)) this.rels.set(main.path, { added: [] });
      for (const [path, r] of this.rels) {
        const p = relPath(path), had = this.src.rels[p];
        let t = had || K.XHDR + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
        if (path === main.path) for (const id of dead) t = t.replace(new RegExp('<Relationship\\b[^>]*?\\sId="' + id + '"[^>]*?(?:/>|>\\s*</Relationship>)'), '');
        if (r.added.length) t = t.replace(/\/>\s*$/, '></Relationships>').replace(/<\/Relationships>\s*$/, () => r.added.map((x) => '<Relationship Id="' + x.id + '" Type="' + x.type + '" Target="' + X.esc(x.target) + '"' + (x.external ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>');
        if (t !== had && (had || r.added.length)) texts.set(p, t);
      }
      // imágenes borradas del documento que ninguna otra parte usa
      for (const id of dead) {
        const path = K.joinPath(main.dir, main.rels[id].target);
        const other = Object.keys(this.src.rels).some((p) => { const from = p.replace(/_rels\/([^/]*)\.rels$/, '$1'), t = texts.get(p) || this.src.rels[p]; return Array.from(t.matchAll(/\sTarget="([^"]+)"/g)).some((m) => K.joinPath(from.replace(/[^/]*$/, ''), m[1]) === path); });
        if (!other) drop.add(path.toLowerCase());
      }
      const media = this.ctx.media, ct = '[Content_Types].xml';
      // una plantilla se guarda como documento: Word no abre un .docx declarado como plantilla
      let types = this.src.types.replace(/wordprocessingml\.template\.main\+xml/, 'wordprocessingml.document.main+xml').replace(/ms-word\.template\.macroEnabledTemplate\.main\+xml/, 'ms-word.document.macroEnabled.main+xml');
      for (const ext of new Set(media.map((m) => m.ext))) if (!new RegExp('<Default\\b[^>]*Extension="' + ext + '"', 'i').test(types)) this.types.unshift('<Default Extension="' + ext + '" ContentType="image/' + ext + '"/>');
      for (const path of drop) types = types.replace(new RegExp('<Override\\b[^>]*PartName="/' + path.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*/>', 'i'), '');
      if (this.types.length) types = types.replace(/<\/Types>\s*$/, () => this.types.join('') + '</Types>');
      if (types !== this.src.types) texts.set(ct, types);
      const out = [];
      for (const n of z.names()) {
        if (drop.has(n.toLowerCase())) continue;
        out.push(texts.has(n) ? { name: n, data: texts.get(n) } : { name: n, raw: z.raw(n) });
        texts.delete(n);
      }
      for (const [name, data] of texts) out.push({ name, data });
      for (const m of media) out.push({ name: main.dir + 'media/' + m.name, data: m.bytes, store: true });
      return out;
    }
  }
  const KEEP = '\u0000'; // el índice no cambió: se deja como está

  // ---------------------------------------------------------------- utilidades
  const rowStart = (tr) => { const ex = X.kid(tr, 'w:tblPrEx'); return ex ? ex.e : tr.i; };
  // hijos de un elemento por nombre local -> XML; con src, los textos salen de esa cadena
  function childMap(node, raw, src) {
    const out = {};
    for (const n of X.kids(node)) out[local(n.n)] = (out[local(n.n)] || '') + (raw ? raw(n) : src.slice(n.s, n.e));
    return out;
  }
  // une los hijos en el orden del formato; los desconocidos van al final
  const join = (map, order) => order.map((k) => map[k] || '').join('') + Object.keys(map).filter((k) => !order.includes(k)).map((k) => map[k]).join('');
  // texto y objetos de uno en uno, con su formato
  function cells(runs) {
    const out = [];
    for (const r of runs) { const m = M.without(r.m, ['src']); if (r.o) out.push({ o: r.o, m }); else for (let i = 0; i < r.x.length; i++) out.push({ x: r.x[i], m }); }
    return out;
  }
  // subsecuencia creciente más larga: qué elementos siguen en su orden (null: elemento nuevo)
  function increasing(keys) {
    const tails = [], prev = [], stay = keys.map(() => false);
    keys.forEach((k, i) => {
      if (k == null) return;
      let a = 0, b = tails.length;
      while (a < b) { const m = (a + b) >> 1; if (keys[tails[m]] < k) a = m + 1; else b = m; }
      prev[i] = a ? tails[a - 1] : -1;
      tails[a] = i;
    });
    for (let i = tails.length ? tails[tails.length - 1] : -1; i >= 0; i = prev[i]) stay[i] = true;
    return stay;
  }

  // textos del paquete que pueden cambiar (se leen una sola vez)
  async function load(o) {
    if (o.src) return;
    const z = o.z, src = { rels: {}, types: await z.text('[Content_Types].xml') };
    for (const n of z.names()) if (/_rels\/[^/]*\.rels$/.test(n)) src.rels[n] = await z.text(n);
    const get = async (path) => {
      if (!path || !z.has(path)) return null;
      if (o.parts[path]) return o.parts[path];
      const { text, root } = K.openRoot(await z.text(path));
      return (o.parts[path] = { path, text, root, rels: {}, items: new Map(), dir: path.replace(/[^/]*$/, '') });
    };
    for (const k of ['styles', 'numbering', 'settings', 'comments', 'commentsExtended', 'footnotes']) src[k] = await get(partOf(o, new RegExp('/' + k + '$')));
    const core = /<Relationship\b[^>]*core-properties"[^>]*>/.exec(src.rels['_rels/.rels'] || ''), target = core && /\sTarget="([^"]+)"/.exec(core[0]);
    src.core = target ? await get(target[1].replace(/^\//, '')) : null;
    o.src = src;
  }

  async function write(doc) {
    const o = doc.origin;
    await load(o);
    const marks = new Set(), revive = new Set();
    // Puede hacer falta repetir: si hay imágenes nuevas que preparar o párrafos que necesitan un marcador.
    for (let turn = 0; turn < 5; turn++) {
      const w = new Writer(doc, new Set(marks), new Set(revive));
      w.build();
      if (w.missing.size) {
        const got = await K.prepareImages(doc, w.missing);
        for (const src of w.missing) o.images.set(src, got.get(src) || null);
      } else if (!w.newMarks.size && !w.orphans.size) return PT.zip.zip(w.files(), K.CT + 'wordprocessingml.document');
      for (const id of w.newMarks) marks.add(id);
      for (const id of w.orphans) revive.add(id);
    }
    throw new Error('No se pudo preparar el documento.');
  }

  // ================================================================ documentos guardados en el navegador
  // Se guarda el .docx original una vez; al reabrir se vuelve a leer con los mismos identificadores y se enlaza.
  const idsOf = (o) => Array.from(o.was.blocks.keys()).join(' ');
  function pack(doc) {
    const o = doc.origin;
    return o && o.bytes && !o.locked ? { bytes: o.bytes, seed: o.seed, ids: idsOf(o), title: o.was.meta.title } : null;
  }
  async function restore(doc, saved) {
    if (!saved || !saved.bytes) return false;
    const o = (await PT.docx.read(saved.bytes, saved.seed)).origin;
    if (!o || idsOf(o) !== saved.ids) return false;
    o.was.meta.title = saved.title;
    // los objetos sin tocar se reconocen por identidad: se vuelven a usar los del original
    O.eachPara(doc, (p) => {
      const old = o.was.blocks.get(p.id), had = new Map();
      if (!old || old.t !== 'p') return;
      for (const r of old.runs) if (r.o) had.set(JSON.stringify(r.o), r.o);
      if (had.size) p.runs = p.runs.map((r) => (r.o && had.has(JSON.stringify(r.o)) ? { o: had.get(JSON.stringify(r.o)), m: r.m } : r));
    });
    doc.origin = o;
    return true;
  }

  PT.keep = { attach, write, pack, restore };
})(typeof window !== 'undefined' ? window : globalThis);
