/* Ecuaciones: LaTeX <-> Word (OMML), MathML y fórmulas escritas como texto. */
module.exports = async function (PT, check, ok) {
  const T = PT.math, X = PT.xml, O = PT.ops;
  const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const omml = (x) => X.root(X.parse(x.replace('<m:oMath>', '<m:oMath ' + NS + '>')));
  const back = (tex) => T.fromOMML(omml(T.toOMML(tex)), X);
  const cases = [
    ['x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}', 'x=\\frac{-b\\pm\\sqrt{b^{2}-4ac}}{2a}'],
    ['\\sum_{i=1}^{n} i = \\frac{n(n+1)}{2}', '\\sum_{i=1}^{n}i=\\frac{n(n+1)}{2}'],
    ['\\int_0^h \\rho g z\\,dz', '\\int_{0}^{h}\\rho gz\\,dz'],
    ['\\tau_b = \\frac{1}{2}\\rho f_w u_b^2', '\\tau_{b}=\\frac{1}{2}\\rho f_{w}u_{b}^{2}'],
    ['\\sqrt[3]{x+1}', '\\sqrt[3]{x+1}'],
    ['\\left( \\frac{a}{b} \\right)^2', '{\\left(\\frac{a}{b}\\right)}^{2}'],
    ['\\left\\{ x \\right.', '\\left\\{x\\right.'],
    ['\\begin{bmatrix} 1 & 0 \\\\ 0 & 1 \\end{bmatrix}', '\\begin{bmatrix}1 & 0 \\\\ 0 & 1\\end{bmatrix}'],
    ['f(x)=\\begin{cases} 1 & x>0 \\\\ 0 & \\text{si no} \\end{cases}', 'f(x)=\\begin{cases}1 & x>0 \\\\ 0 & \\text{si no}\\end{cases}'],
    ['\\begin{aligned} a &= b \\\\ c &= d \\end{aligned}', '\\begin{aligned}a&=b \\\\ c&=d\\end{aligned}'],
    ['\\lim_{x\\to 0} \\frac{\\sin x}{x}=1', '\\lim_{x\\to0}\\frac{\\sin x}{x}=1'],
    ['\\vec{F}=m\\ddot{x}', '\\vec{F}=m\\ddot{x}'], ['\\overline{AB}', '\\overline{AB}'], ['\\binom{n}{k}', '\\binom{n}{k}'],
    ['\\mathbf{K}\\mathbf{u}=\\mathbf{f}', '\\mathbf{K}\\mathbf{u}=\\mathbf{f}'], ['x\\in\\mathbb{R}', 'x\\in\\mathbb{R}'],
    ["f'(x)", "f'(x)"], ['\\nabla\\cdot\\vec{u}=0', '\\nabla\\cdot\\vec{u}=0'],
    ['\\frac{\\partial u}{\\partial t}', '\\frac{\\partial u}{\\partial t}'], ['\\underbrace{a+b}_{c}', '\\underbrace{a+b}_{c}'],
    ['{}^{14}C', '{}^{14}C'], ['{}_a^b X', '{}_{a}^{b}X'], ['\\left\\{ x \\middle| x>0 \\right\\}', '\\left\\{x \\middle| x>0\\right\\}'],
    ['50\\,\\% \\alpha b', '50\\,\\%\\alpha b'], ['Q_{\\text{máx}}', 'Q_{\\text{máx}}'], ['\\left\\langle u \\right\\rangle', '\\left\\langle u\\right\\rangle'],
  ];
  for (const [tex, want] of cases) { check('Word: ' + tex, back(tex), want); check('estable: ' + tex, back(want), want); check('sin avisos: ' + tex, T.check(tex), []); ok('se puede dibujar: ' + tex, X.root(X.parse(T.toMathML(tex))).n.length > 0 && !/undefined/.test(T.toMathML(tex) + T.toOMML(tex))); }
  ok('la sumatoria no deja cuadros vacíos', !/<m:e><\/m:e>/.test(T.toOMML('\\sum_{i=1}^n x_i + \\int f')));
  check('delimitadores', ['$x$', '$$x$$', '\\(x\\)', '\\[x\\]', '\\begin{equation}x\\label{a}\\end{equation}'].map(T.clean), ['x', 'x', 'x', 'x', 'x']);
  check('errores', [T.check('\\frac{a}{b'), T.check('\\nose x'), T.check('\\left( a')], [['falta cerrar una llave }'], ['\\nose'], ['falta \\right']]);
  for (const x of ['', '{', '}', '\\', '^', '_', '\\left', '\\begin{', '\\frac', 'a & b', '\\\\', '\\end{x}', '\\sqrt[', '$']) ok('no se cuelga: ' + x, typeof T.toOMML(x) === 'string' && typeof T.toMathML(x) === 'string');
  check('texto', T.toText('\\frac{a+b}{2} \\le \\sqrt{x}'), '(a + b)/2 ≤ √x');
  check('fórmulas en un texto', T.find('Sea $x_i$ y \\(a\\); cuesta $100 y $200. $$E=mc^2$$').map((f) => [f.tex, f.display]), [['x_i', false], ['a', false], ['E=mc^2', true]]);
  // ecuación hecha en Word, con propiedades que aquí no se usan
  const word = '<m:oMath ' + NS + '><m:sSub><m:sSubPr><m:ctrlPr><w:rPr><w:i/></w:rPr></m:ctrlPr></m:sSubPr><m:e><m:r><m:t>q</m:t></m:r></m:e><m:sub><m:r><m:t>s</m:t></m:r></m:sub></m:sSub><m:r><m:t>=0.05α</m:t></m:r><m:nary><m:naryPr><m:chr m:val="∑"/><m:supHide m:val="1"/></m:naryPr><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup/><m:e><m:r><m:t>𝑥</m:t></m:r></m:e></m:nary></m:oMath>';
  check('leer una ecuación de Word', T.fromOMML(X.root(X.parse(word)), X), 'q_{s}=0.05\\alpha\\sum_{i}x');
  // documento completo
  const d = PT.Doc.blank(), p = d.body[0].id;
  d.tx('a', () => { O.insertAtom(d, O.caret({ id: p, off: 0 }), { k: 'eq', tex: 'E=mc^2' }); });
  d.tx('b', () => { const r = O.split(d, { id: p, off: 1 }); O.insertText(d, O.caret(r), 'Donde '); O.insertAtom(d, O.caret(d.endPos('body')), { k: 'eq', tex: '\\rho' }); });
  const buf = await (await PT.docx.write(d)).arrayBuffer(), xml = await PT.zip.unzip(buf).text('word/document.xml');
  check('sola va en su línea y entre texto va en línea', [xml.split('<m:oMathPara>').length - 1, xml.split('<m:oMath>').length - 1], [1, 2]);
  check('la ecuación sola se lee centrada o como estaba', [(await PT.docx.read(await (await PT.docx.write(d)).arrayBuffer())).body[0].al, /<m:jc m:val="(\w+)"/.exec(xml)[1]], [null, 'left']);
  const r = await PT.docx.read(buf), eqs = (doc) => doc.body.flatMap((b) => b.runs || []).filter((x) => x.o && x.o.k === 'eq').map((x) => x.o.tex);
  check('ida y vuelta en .docx', eqs(r), ['E=mc^{2}', '\\rho']);
  check('las ecuaciones ya no se pierden en Word', PT.docx.lossy(d), []);
  r.tx('c', () => O.insertText(r, O.caret(r.endPos('body')), '.'));
  const again = await PT.zip.unzip(await (await PT.docx.write(r)).arrayBuffer()).text('word/document.xml');
  ok('guardar en el mismo archivo conserva las ecuaciones', again.includes(/<m:oMathPara>.*?<\/m:oMathPara>/.exec(xml)[0]));
  // la alineación de una ecuación sola es suya, no del párrafo
  const jcs = async (x) => /<m:jc m:val="(\w+)"/.exec(await PT.zip.unzip(await (await PT.docx.write(x)).arrayBuffer()).text('word/document.xml'))[1];
  r.tx('al', () => O.setPara(r, [r.body[0].id], { al: 'right' }));
  const r2 = await PT.docx.read(await (await PT.docx.write(r)).arrayBuffer());
  check('cambiar la alineación de la ecuación', [await jcs(r), r2.body[0].al], ['right', 'right']);
  // convertir el LaTeX que ya está escrito en el texto
  const paras = (...t) => { const x = PT.Doc.blank(); x.tx('t', () => O.insertPlain(x, O.caret({ id: x.body[0].id, off: 0 }), t.join('\n'))); return x; };
  const shape = (x) => x.body.map((b) => (b.al === 'center' ? '^' : '') + b.runs.map((r) => (r.o ? '[' + r.o.tex + ']' : r.x)).join(''));
  const c = paras('Con $a_1$ y $b_2$, cuesta $5.', 'Así $$x=1$$ queda.', '$$', '\\frac{a}{b}', '+1', '$$', 'Fin \\(z\\)');
  let n = 0;
  c.tx('x', () => { n = T.convert(c); });
  check('convertir todo el documento', [n, shape(c)], [5, ['Con [a_1] y [b_2], cuesta $5.', 'Así ', '^[x=1]', ' queda.', '^[\\frac{a}{b}\n+1]', 'Fin [z]']]);
  c.undo();
  check('deshacer la conversión', shape(c).length, 7);
  c.tx('x', () => { n = T.convert(c, [c.body[0].id]); });
  check('convertir solo lo seleccionado', [n, shape(c)[1]], [2, 'Así $$x=1$$ queda.']);
  const put = paras('Antes después');
  put.tx('x', () => T.put(put, O.caret({ id: put.body[0].id, off: 5 }), 'y', true));
  check('insertar en su propia línea', shape(put), ['Antes', '^[y]', ' después']);
  const q = paras('$f’(x)$');
  q.tx('x', () => T.convert(q));
  check('las comillas tipográficas vuelven a ser primas', shape(q), ["[f'(x)]"]);
  const md = PT.convert.fromMarkdown('Sea $a_1$ de $5 y \\(b\\).\n\n$$\nE=mc^2\n$$\n\n\\[x=1\\]\n');
  check('Markdown', shape(md), ['Sea [a_1] de $5 y [b].', '^[E=mc^2]', '^[x=1]']);
  ok('Markdown de vuelta', /\$\$E=mc\^2\$\$/.test(PT.convert.toMarkdown(md)));
};
