/* Ecuaciones: LaTeX -> árbol -> MathML (pantalla y web), OMML (ecuaciones editables de Word) y texto; y OMML -> LaTeX al abrir.
   El documento guarda siempre el LaTeX. Lo que no se reconoce se muestra tal cual y check() lo señala. */
(function (root) {
  'use strict';
  const PT = root.PT;
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const words = (s) => Object.fromEntries(s.trim().split(/\s+/).map((x) => { const i = x.indexOf(':'); return [x.slice(0, i), x.slice(i + 1)]; }));

  // ---------------------------------------------------------------- símbolos (el primero de cada carácter es el que se usa al leer de Word)
  const LETTERS = words('alpha:α beta:β gamma:γ delta:δ varepsilon:ε epsilon:ϵ zeta:ζ eta:η theta:θ vartheta:ϑ iota:ι kappa:κ lambda:λ mu:μ nu:ν xi:ξ pi:π varpi:ϖ rho:ρ varrho:ϱ sigma:σ varsigma:ς tau:τ upsilon:υ varphi:φ phi:ϕ chi:χ psi:ψ omega:ω Gamma:Γ Delta:Δ Theta:Θ Lambda:Λ Xi:Ξ Pi:Π Sigma:Σ Upsilon:Υ Phi:Φ Psi:Ψ Omega:Ω infty:∞ partial:∂ nabla:∇ ell:ℓ hbar:ℏ emptyset:∅ varnothing:∅ Re:ℜ Im:ℑ aleph:ℵ imath:ı jmath:ȷ degree:° prime:′ angle:∠ triangle:△ square:□ forall:∀ exists:∃ nexists:∄ top:⊤ bot:⊥ dots:… ldots:… cdots:⋯ vdots:⋮ ddots:⋱');
  const OPS = words('pm:± mp:∓ times:× div:÷ cdot:⋅ ast:∗ star:⋆ circ:∘ bullet:∙ oplus:⊕ ominus:⊖ otimes:⊗ odot:⊙ cup:∪ cap:∩ setminus:∖ wedge:∧ land:∧ vee:∨ lor:∨ neg:¬ lnot:¬ leq:≤ le:≤ geq:≥ ge:≥ neq:≠ ne:≠ approx:≈ equiv:≡ sim:∼ simeq:≃ cong:≅ propto:∝ ll:≪ gg:≫ leqslant:⩽ geqslant:⩾ lesssim:≲ gtrsim:≳ doteq:≐ triangleq:≜ in:∈ notin:∉ ni:∋ subset:⊂ supset:⊃ subseteq:⊆ supseteq:⊇ perp:⟂ parallel:∥ mid:∣ to:→ rightarrow:→ leftarrow:← gets:← leftrightarrow:↔ uparrow:↑ downarrow:↓ Rightarrow:⇒ implies:⇒ Leftarrow:⇐ Leftrightarrow:⇔ iff:⇔ mapsto:↦ longrightarrow:⟶ longleftarrow:⟵ rightleftharpoons:⇌ therefore:∴ because:∵ colon::');
  const BIG = words('sum:∑ prod:∏ coprod:∐ int:∫ iint:∬ iiint:∭ oint:∮ bigcup:⋃ bigcap:⋂ bigoplus:⨁ bigotimes:⨂ bigvee:⋁ bigwedge:⋀');
  const FUNCS = 'sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan log ln lg exp det dim ker deg arg gcd hom Pr sen tg senh tgh arcsen arctg'.split(' ');
  const LIMS = 'lim max min sup inf limsup liminf'.split(' ');
  const ACC = { hat: '\u0302', widehat: '\u0302', tilde: '\u0303', widetilde: '\u0303', bar: '\u0305', dot: '\u0307', ddot: '\u0308', dddot: '\u20DB', vec: '\u20D7', check: '\u030C', breve: '\u0306', acute: '\u0301', grave: '\u0300', overrightarrow: '\u20D7', mathring: '\u030A' };
  const ACC_ML = { '\u0302': '^', '\u0303': '~', '\u0305': '¯', '\u0304': '¯', '\u0307': '˙', '\u0308': '¨', '\u20DB': '⃛', '\u20D7': '→', '\u030C': 'ˇ', '\u0306': '˘', '\u0301': '´', '\u0300': '`', '\u030A': '˚' };
  const FENCE = { '(': '(', ')': ')', '[': '[', ']': ']', '|': '|', '/': '/', '.': '', '<': '⟨', '>': '⟩', '\\{': '{', '\\}': '}', '\\lbrace': '{', '\\rbrace': '}', '\\|': '‖', '\\Vert': '‖', '\\lVert': '‖', '\\rVert': '‖', '\\vert': '|', '\\lvert': '|', '\\rvert': '|', '\\langle': '⟨', '\\rangle': '⟩', '\\lfloor': '⌊', '\\rfloor': '⌋', '\\lceil': '⌈', '\\rceil': '⌉', '\\lbrack': '[', '\\rbrack': ']' };
  const FENCE_TEX = { '': '.', '{': '\\{', '}': '\\}', '‖': '\\|', '⟨': '\\langle', '〈': '\\langle', '⟩': '\\rangle', '〉': '\\rangle', '⌊': '\\lfloor', '⌋': '\\rfloor', '⌈': '\\lceil', '⌉': '\\rceil', '∣': '|', '∥': '\\|' };
  const SPACES = { ',': ['\u2009', 0.167], ':': ['\u2005', 0.222], '>': ['\u2005', 0.222], ';': ['\u2004', 0.278], ' ': ['\u00a0', 0.25], '!': ['', 0], quad: ['\u2003', 1], qquad: ['\u2003\u2003', 2] };
  // variantes de letra: [m:scr, m:sty, mathvariant]
  const VARIANT = { mathrm: ['', 'p'], operatorname: ['', 'p'], mathit: ['', 'i'], mathbf: ['', 'b'], boldsymbol: ['', 'bi'], bm: ['', 'bi'], mathbb: ['double-struck', 'p'], mathcal: ['script', 'p'], mathscr: ['script', 'p'], mathfrak: ['fraktur', 'p'], mathsf: ['sans-serif', 'p'], mathtt: ['monospace', 'p'] };
  const MATRIX = { matrix: ['', ''], smallmatrix: ['', ''], pmatrix: ['(', ')'], bmatrix: ['[', ']'], Bmatrix: ['{', '}'], vmatrix: ['|', '|'], Vmatrix: ['‖', '‖'], array: ['', ''], cases: ['{', ''], rcases: ['', '}'] };
  const LINES = new Set(['aligned', 'align', 'align*', 'split', 'gathered', 'gather', 'gather*', 'eqnarray', 'eqnarray*', 'multline', 'multline*', 'alignedat']);

  // ---------------------------------------------------------------- LaTeX -> árbol
  // quita los delimitadores que suelen venir al copiar: $…$, $$…$$, \(…\), \[…\], equation
  function clean(tex) {
    let s = String(tex == null ? '' : tex).trim();
    for (const re of [/^\$\$([\s\S]*)\$\$$/, /^\$([^$]*)\$$/, /^\\\(([\s\S]*)\\\)$/, /^\\\[([\s\S]*)\\\]$/, /^\\begin\{(?:equation|displaymath|math)\*?\}([\s\S]*)\\end\{(?:equation|displaymath|math)\*?\}$/]) { const m = re.exec(s); if (m) s = m[1].trim(); }
    return s.replace(/\\(label|nonumber|notag)(\{[^}]*\})?/g, '').replace(/[’‘]/g, "'").trim();
  }
  function parse(tex) {
    const s = clean(tex), bad = [];
    let i = 0;
    const row = (c) => (c.length === 1 ? c[0] : { t: 'row', c });
    const skip = () => { for (;;) { while (i < s.length && /\s/.test(s[i])) i++; if (s[i] !== '%') return; while (i < s.length && s[i] !== '\n') i++; } };
    // siguiente orden sin consumirla
    const ahead = () => { if (s[i] !== '\\') return s[i] || ''; const m = /^\\([a-zA-Z]+\*?|[\s\S])/.exec(s.slice(i)); return m ? m[0].replace(/^(\\[a-zA-Z]+)\*$/, (x, y) => y) : '\\'; };
    const rawGroup = () => { // texto literal entre llaves
      skip();
      if (s[i] !== '{') { const c = ahead(); i += Math.max(1, c.length); return c; }
      let d = 0, out = '';
      for (; i < s.length; i++) { const c = s[i]; if (c === '\\' && /[{}%$#&_\\ ]/.test(s[i + 1] || '')) { out += s[++i]; continue; } if (c === '{') { if (d++) out += c; } else if (c === '}') { if (!--d) { i++; return out; } out += c; } else out += c; }
      bad.push('falta cerrar una llave }');
      return out;
    };
    const group = () => {
      skip();
      if (s[i] === '{') { i++; const r = seq((x) => x === '}'); if (s[i] === '}') i++; else bad.push('falta cerrar una llave }'); return r; }
      if (i >= s.length || s[i] === '}' || s[i] === '&') { bad.push('falta un argumento'); return row([]); }
      return s[i] === '\\' ? atom() : single();
    };
    const single = () => { const c = String.fromCodePoint(s.codePointAt(i)); i += c.length; return leaf(c); }; // x^23 es x²3, como en LaTeX
    const optional = () => { skip(); if (s[i] !== '[') return null; i++; const r = seq((x) => x === ']'); if (s[i] === ']') i++; return r; };
    const leaf = (c) => (/[0-9]/.test(c) ? { t: 'n', x: c } : /\p{L}/u.test(c) || /[∞∂∇∅]/.test(c) ? { t: 'i', x: c } : { t: 'o', x: c === '-' ? '−' : c === '*' ? '∗' : c === "'" ? '′' : c });
    const fence = () => { skip(); const c = ahead(); i += c.length; if (c in FENCE) return FENCE[c]; bad.push('delimitador «' + c + '»'); return c; };
    function atom() {
      skip();
      const c = s[i];
      if (c === '{') return group();
      if (c !== '\\') {
        const num = /^\d+(?:[.,]\d+)*/.exec(s.slice(i));
        if (num) { i += num[0].length; return { t: 'n', x: num[0] }; }
        if (c === '~') { i++; return { t: 'sp', x: ' ' }; }
        if (c === '$') { i++; bad.push('sobra un signo $'); return row([]); }
        return single();
      }
      const m = /^\\([a-zA-Z]+)\*?/.exec(s.slice(i));
      if (!m) {
        const x = s[i + 1]; i += 2;
        if (x == null) { bad.push('barra \\ suelta'); return row([]); }
        if (SPACES[x]) return { t: 'sp', x };
        if (x === '|') return { t: 'o', x: '‖' };
        if (/[{}%$#&_]/.test(x)) return { t: 'o', x };
        bad.push('\\' + x);
        return { t: 'o', x };
      }
      const name = m[1];
      i += m[1].length + 1;
      if (/^(operatorname|tag)$/.test(name) && s[i] === '*') { i++; if (name === 'operatorname') return { t: 'fn', x: rawGroup(), lim: true }; }
      if (LETTERS[name]) return { t: 'i', x: LETTERS[name], up: /^\p{Lu}/u.test(name) || !/\p{L}/u.test(LETTERS[name]) };
      if (OPS[name]) return { t: 'o', x: OPS[name] };
      if (BIG[name]) return { t: 'big', x: BIG[name] };
      if (FUNCS.includes(name)) return { t: 'fn', x: name };
      if (LIMS.includes(name)) return { t: 'fn', x: name, lim: true };
      if (ACC[name]) return { t: 'acc', ch: ACC[name], e: group() };
      if (SPACES[name]) return { t: 'sp', x: name };
      if (name === 'operatorname') return { t: 'fn', x: rawGroup() };
      if (VARIANT[name]) return { t: 'var', k: name, e: group() };
      switch (name) {
        case 'frac': case 'dfrac': case 'tfrac': case 'cfrac': { const a = group(); return { t: 'frac', a, b: group() }; }
        case 'binom': case 'dbinom': case 'tbinom': { const a = group(); return { t: 'fence', l: '(', r: ')', c: [{ t: 'frac', a, b: group(), bar: false }] }; }
        case 'sqrt': { const n = optional(); return { t: 'sqrt', n, e: group() }; }
        case 'text': case 'textrm': case 'textnormal': case 'mbox': case 'hbox': case 'textit': case 'textbf': return { t: 'text', x: rawGroup(), b: name === 'textbf', i: name === 'textit' };
        case 'tag': return { t: 'row', c: [{ t: 'sp', x: 'qquad' }, { t: 'text', x: '(' + rawGroup() + ')' }] };
        case 'overline': return { t: 'bar', pos: 'top', e: group() };
        case 'underline': return { t: 'bar', pos: 'bot', e: group() };
        case 'overbrace': return { t: 'brace', pos: 'top', e: group() };
        case 'underbrace': return { t: 'brace', pos: 'bot', e: group() };
        case 'overset': case 'stackrel': { const a = group(); return { t: 'lims', e: group(), sup: a }; }
        case 'underset': { const a = group(); return { t: 'lims', e: group(), sub: a }; }
        case 'boxed': case 'fbox': return { t: 'box', e: group() };
        case 'not': { const e = atom(); if (e.t === 'o') return { t: 'o', x: (e.x + '\u0338').normalize('NFC') }; return e; }
        case 'left': {
          const l = fence(), parts = [];
          for (;;) {
            parts.push(seq((x) => x === '\\right' || x === '\\middle'));
            const x = ahead();
            if (x === '\\middle') { i += 7; const d = fence(); parts.push(d); continue; }
            if (x === '\\right') { i += 6; const r = fence(), seps = parts.filter((p) => typeof p === 'string'); return { t: 'fence', l, r, sep: seps[0] || '', c: parts.filter((p) => typeof p !== 'string') }; }
            bad.push('falta \\right');
            return { t: 'fence', l, r: '', c: parts };
          }
        }
        case 'right': fence(); bad.push('sobra \\right'); return row([]);
        case 'big': case 'Big': case 'bigg': case 'Bigg': case 'bigl': case 'bigr': case 'Bigl': case 'Bigr': case 'biggl': case 'biggr': case 'Biggl': case 'Biggr': case 'bigm': return { t: 'o', x: fence() };
        case 'displaystyle': case 'textstyle': case 'scriptstyle': case 'limits': case 'nolimits': case 'centering': case 'rm': case 'bf': case 'it': return row([]);
        case 'begin': return environment(rawGroup());
        case 'end': rawGroup(); bad.push('sobra \\end'); return row([]);
        default:
          if (FENCE['\\' + name]) return { t: 'o', x: FENCE['\\' + name] };
          bad.push('\\' + name);
          return { t: 'text', x: '\\' + name, bad: true };
      }
    }
    function environment(name) {
      const lines = LINES.has(name);
      if (!lines && !MATRIX[name]) { bad.push('entorno «' + name + '»'); }
      let al = '';
      if (name === 'array') al = rawGroup().replace(/[^lcr]/g, '');
      if (name === 'alignedat') rawGroup();
      const rows = [[]];
      for (;;) {
        const e = seq((x) => x === '&' || x === '\\\\' || x === '\\cr' || x === '\\end');
        if (!(e.t === 'row' && !e.c.length && ahead() === '\\end' && !rows[rows.length - 1].length)) rows[rows.length - 1].push(e);
        const x = ahead();
        if (x === '&') i++;
        else if (x === '\\\\' || x === '\\cr') { i += x.length; const o = /^\s*\[[^\]]*\]/.exec(s.slice(i)); if (o) i += o[0].length; rows.push([]); } else {
          if (x === '\\end') { i += 4; rawGroup(); } else bad.push('falta \\end{' + name + '}');
          break;
        }
      }
      while (rows.length > 1 && !rows[rows.length - 1].length) rows.pop();
      if (lines) return { t: 'lines', rows };
      const [l, r] = MATRIX[name] || ['', ''], n = Math.max(1, ...rows.map((x) => x.length));
      for (const x of rows) while (x.length < n) x.push(row([]));
      return { t: 'mat', rows, l, r, al: /cases/.test(name) ? 'l' : al, name: MATRIX[name] ? name : 'matrix' };
    }
    function seq(stop) {
      const out = [];
      for (;;) {
        skip();
        if (i >= s.length) break;
        const x = ahead();
        if (stop && stop(x)) break;
        if (x === '}' || x === '&' || x === '\\\\') { if (stop && x !== '}') break; bad.push(x === '}' ? 'sobra una llave }' : 'hay un «' + x + '» fuera de una matriz'); i += x.length; continue; }
        if (x === '\\hline') { i += 6; continue; }
        const base = x === '^' || x === '_' ? row([]) : atom();
        let sub = null, sup = null;
        for (;;) {
          skip();
          const y = ahead();
          if (y === '\\limits' || y === '\\nolimits') { i += y.length; continue; }
          if (y === "'") { let p = ''; while (s[i] === "'") { p += '′'; i++; } sup = row((sup ? [sup] : []).concat({ t: 'o', x: p })); continue; }
          if (y === '_' && !sub) { i++; sub = group(); continue; }
          if (y === '^' && (!sup || (sup.t === 'o' && /^′+$/.test(sup.x)))) { i++; const g = group(); sup = sup ? row([sup, g]) : g; continue; }
          if (y === '_' || y === '^') { bad.push('dos ' + (y === '_' ? 'subíndices' : 'superíndices') + ' seguidos'); i++; group(); continue; }
          break;
        }
        if (base.t === 'row' && !base.c.length && !sub && !sup) continue;
        out.push(sub || sup ? (base.t === 'brace' || (base.t === 'fn' && base.lim) ? { t: 'lims', e: base, sub, sup } : { t: 'scr', b: base, sub, sup }) : base);
      }
      return row(out);
    }
    const tree = seq(null);
    return { tree, bad: Array.from(new Set(bad)) };
  }
  const list = (n) => (n.t === 'row' ? n.c : [n]);
  const isEmpty = (n) => !n || (n.t === 'row' && !n.c.length);

  // ---------------------------------------------------------------- árbol -> MathML
  const mrow = (n, v) => '<mrow>' + list(n).map((x) => ml(x, v)).join('') + '</mrow>';
  const MV = { mathbf: 'b', boldsymbol: 'bi', bm: 'bi', mathbb: 'bb', mathcal: 'cal', mathscr: 'cal', mathfrak: 'frak', mathsf: 'sf', mathtt: 'tt' };
  const HOLES = { bb: { C: 'ℂ', H: 'ℍ', N: 'ℕ', P: 'ℙ', Q: 'ℚ', R: 'ℝ', Z: 'ℤ' }, cal: { B: 'ℬ', E: 'ℰ', F: 'ℱ', H: 'ℋ', I: 'ℐ', L: 'ℒ', M: 'ℳ', R: 'ℛ', e: 'ℯ', g: 'ℊ', o: 'ℴ' }, frak: { C: 'ℭ', H: 'ℌ', I: 'ℑ', R: 'ℜ', Z: 'ℨ' } };
  const PLANES = { b: [0x1D400, 0x1D7CE], bi: [0x1D468, 0x1D7CE], bb: [0x1D538, 0x1D7D8], cal: [0x1D49C, 0], frak: [0x1D504, 0], sf: [0x1D5A0, 0x1D7E2], tt: [0x1D670, 0x1D7F6] };
  function styled(ch, v) {
    const p = PLANES[v];
    if (!p) return ch;
    if (HOLES[v] && HOLES[v][ch]) return HOLES[v][ch];
    const c = ch.codePointAt(0);
    if (c >= 65 && c <= 90) return String.fromCodePoint(p[0] + c - 65);
    if (c >= 97 && c <= 122) return String.fromCodePoint(p[0] + 26 + c - 97);
    if (c >= 48 && c <= 57 && p[1]) return String.fromCodePoint(p[1] + c - 48);
    const g = v === 'b' ? 0x1D6A8 : v === 'bi' ? 0x1D71C : 0;
    if (g && c >= 0x391 && c <= 0x3A9) return String.fromCodePoint(g + c - 0x391);
    if (g && c >= 0x3B1 && c <= 0x3C9) return String.fromCodePoint(g + 26 + c - 0x3B1);
    return ch;
  }
  const plain = (n) => list(n).map((x) => (x.t === 'row' ? plain(x) : x.t === 'sp' ? (SPACES[x.x] || [' '])[0] : x.x || (x.e ? plain(x.e) : ''))).join('');
  const NARY = /[∑∏∐∫∬∭∮⋃⋂⨁⨂⋁⋀]/, INT = /[∫∬∭∮]/;
  function scripts(kind, base, sub, sup) {
    const k = kind === 'lims' ? ['munder', 'mover', 'munderover'] : ['msub', 'msup', 'msubsup'];
    const tag = sub && sup ? k[2] : sub ? k[0] : k[1];
    return '<' + tag + '>' + base + (sub || '') + (sup || '') + '</' + tag + '>';
  }
  function ml(n, v) {
    switch (n.t) {
      case 'row': return mrow(n, v);
      case 'n': return '<mn>' + esc(Array.from(n.x).map((c) => styled(c, v)).join('')) + '</mn>';
      case 'i': return '<mi' + (n.up || v === 'rm' ? ' mathvariant="normal"' : '') + '>' + esc(styled(n.x, v)) + '</mi>';
      case 'o': return '<mo' + (/^[()[\]{}|‖⟨⟩⌊⌋⌈⌉/]$/.test(n.x) ? ' stretchy="false"' : '') + '>' + esc(n.x) + '</mo>';
      case 'big': return '<mo>' + n.x + '</mo>';
      case 'fn': return '<mi>' + esc(n.x) + '</mi>' + (n.lim ? '' : '<mspace width="0.167em"/>');
      case 'sp': return '<mspace width="' + (SPACES[n.x] || [0, 0.25])[1] + 'em"/>';
      case 'text': return '<mtext' + (n.bad ? ' style="color:#c5221f"' : n.b ? ' style="font-weight:bold"' : n.i ? ' style="font-style:italic"' : '') + '>' + esc(n.x.replace(/^ | $/g, '\u00a0')) + '</mtext>';
      case 'var': {
        if (/^(mathrm|operatorname)$/.test(n.k) && list(n.e).every((x) => x.t === 'i' || x.t === 'n')) return '<mi mathvariant="normal">' + esc(plain(n.e)) + '</mi>';
        return mrow(n.e, MV[n.k] || (n.k === 'mathrm' ? 'rm' : ''));
      }
      case 'frac': return '<mfrac' + (n.bar === false ? ' linethickness="0"' : '') + '>' + mrow(n.a, v) + mrow(n.b, v) + '</mfrac>';
      case 'sqrt': return n.n ? '<mroot>' + mrow(n.e, v) + mrow(n.n, v) + '</mroot>' : '<msqrt>' + mrow(n.e, v) + '</msqrt>';
      case 'scr': return scripts(n.b.t === 'big' && !INT.test(n.b.x) ? 'lims' : 'scr', ml(n.b, v), n.sub && mrow(n.sub, v), n.sup && mrow(n.sup, v));
      case 'lims': {
        const base = n.e.t === 'fn' ? '<mi>' + esc(n.e.x) + '</mi>' : ml(n.e, v);
        return scripts('lims', base, n.sub && mrow(n.sub, v), n.sup && mrow(n.sup, v));
      }
      case 'acc': return '<mover accent="true">' + mrow(n.e, v) + '<mo stretchy="' + (n.ch === '\u20D7' && list(n.e).length > 1) + '">' + (ACC_ML[n.ch] || n.ch) + '</mo></mover>';
      case 'bar': return n.pos === 'top' ? '<mover>' + mrow(n.e, v) + '<mo stretchy="true">¯</mo></mover>' : '<munder>' + mrow(n.e, v) + '<mo stretchy="true">_</mo></munder>';
      case 'brace': return n.pos === 'top' ? '<mover>' + mrow(n.e, v) + '<mo stretchy="true">⏞</mo></mover>' : '<munder>' + mrow(n.e, v) + '<mo stretchy="true">⏟</mo></munder>';
      case 'box': return '<mrow style="border:1px solid;padding:0.2em">' + mrow(n.e, v) + '</mrow>';
      case 'fence': {
        const f = (x, form) => (x ? '<mo form="' + form + '" stretchy="true">' + esc(x) + '</mo>' : '');
        return '<mrow>' + f(n.l, 'prefix') + n.c.map((x) => mrow(x, v)).join(f(n.sep || '', 'infix')) + f(n.r, 'postfix') + '</mrow>';
      }
      case 'mat': {
        const side = { l: 'left', c: 'center', r: 'right' };
        const t = '<mtable>' + n.rows.map((r) => '<mtr>' + r.map((x, k) => '<mtd style="text-align:' + (side[n.al === 'l' ? 'l' : n.al[k]] || 'center') + '">' + mrow(x, v) + '</mtd>').join('') + '</mtr>').join('') + '</mtable>';
        const f = (x) => (x ? '<mo stretchy="true">' + esc(x) + '</mo>' : '');
        return '<mrow>' + f(n.l) + t + f(n.r) + '</mrow>';
      }
      case 'lines': {
        const one = n.rows.every((r) => r.length < 2);
        return '<mtable displaystyle="true">' + n.rows.map((r) => '<mtr>' + r.map((x, k) => '<mtd style="text-align:' + (one ? 'center' : k % 2 ? 'left' : 'right') + ';padding-left:' + (k && k % 2 === 0 ? '1.5em' : '0') + ';padding-right:0">' + mrow(k % 2 && !one ? { t: 'row', c: [{ t: 'row', c: [] }].concat(list(x)) } : x, v) + '</mtd>').join('') + '</mtr>').join('') + '</mtable>';
      }
      default: return '';
    }
  }

  // ---------------------------------------------------------------- árbol -> OMML
  function toOMML(tex, rPr) {
    const w = '<w:rPr>' + (rPr || '<w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>') + '</w:rPr>';
    const run = (x, pr) => (x === '' ? '' : '<m:r>' + (pr ? '<m:rPr>' + pr + '</m:rPr>' : '') + w + '<m:t xml:space="preserve">' + esc(x) + '</m:t></m:r>');
    const sty = (v, up) => (v ? (v[0] ? '<m:scr m:val="' + v[0] + '"/>' : '') + '<m:sty m:val="' + v[1] + '"/>' : up ? '<m:sty m:val="p"/>' : '');
    const val = (tag, x) => '<m:' + tag + ' m:val="' + esc(x) + '"/>';
    const el = (tag, n, v) => '<m:' + tag + '>' + (typeof n === 'string' ? n : n ? all(list(n), v) : '') + '</m:' + tag + '>';
    const upright = (n) => run(n, '<m:sty m:val="p"/>');
    const delim = (l, r, items, sep) => '<m:d><m:dPr>' + val('begChr', l) + (sep ? val('sepChr', sep) : '') + val('endChr', r) + '</m:dPr>' + items.map((x) => '<m:e>' + x + '</m:e>').join('') + '</m:d>';
    const isBig = (n) => n.t === 'big' || (n.t === 'scr' && n.b.t === 'big'), isFn = (n) => n.t === 'fn' || (/^(scr|lims)$/.test(n.t) && (n.b || n.e).t === 'fn');
    // Word necesita saber a qué se aplican la sumatoria y las funciones; si no, muestra un cuadro vacío
    const reach = (ns, k) => { let j = k; while (j < ns.length && !(ns[j].t === 'o' && /[=<>≤≥≈≡→⇒,;+−)\]}]/.test(ns[j].x) && j > k)) j++; return j; };
    function all(ns, v) {
      let out = '';
      for (let k = 0; k < ns.length; k++) {
        const n = ns[k];
        // índices delante de su base: {}^{14}C. Un hueco vacío se vería en Word como un cuadro
        if (n.t === 'scr' && isEmpty(n.b)) {
          const none = run('\u200b'), next = ns[k + 1];
          if (next) { out += '<m:sPre><m:sub>' + (n.sub ? all(list(n.sub), v) : none) + '</m:sub><m:sup>' + (n.sup ? all(list(n.sup), v) : none) + '</m:sup><m:e>' + one(next, v) + '</m:e></m:sPre>'; k++; } else out += one(Object.assign({}, n, { b: { t: 'text', x: '\u200b' } }), v);
          continue;
        }
        if (isBig(n)) {
          const j = reach(ns, k + 1), b = n.t === 'scr' ? n.b : n;
          if (j > k + 1) {
            out += '<m:nary><m:naryPr>' + val('chr', b.x) + val('limLoc', INT.test(b.x) ? 'subSup' : 'undOvr') + (n.sub ? '' : val('subHide', '1')) + (n.sup ? '' : val('supHide', '1')) + '</m:naryPr>' + el('sub', n.sub, v) + el('sup', n.sup, v) + '<m:e>' + all(ns.slice(k + 1, j), v) + '</m:e></m:nary>';
            k = j - 1;
            continue;
          }
        } else if (isFn(n)) {
          let j = k + 1;
          while (j < ns.length && ns[j].t === 'sp') j++;
          if (j < ns.length && ns[j].t !== 'o') { out += '<m:func><m:fName>' + one(n, v) + '</m:fName><m:e>' + all(isFn(ns[j]) || isBig(ns[j]) ? ns.slice(j) : [ns[j]], v) + '</m:e></m:func>'; if (isFn(ns[j]) || isBig(ns[j])) return out; k = j; continue; }
        }
        out += one(n, v);
      }
      return out;
    }
    function one(n, v) {
      switch (n.t) {
        case 'row': return all(n.c, v);
        case 'n': return run(n.x, sty(v));
        case 'i': return run(n.x, sty(v, n.up));
        case 'o': return run(n.x, v && v[1] !== 'p' ? sty(v) : '');
        case 'big': case 'fn': return upright(n.x);
        case 'sp': return run((SPACES[n.x] || [' '])[0], '');
        case 'text': return run(n.x, '<m:nor/>').replace('</w:rPr>', (n.b ? '<w:b/>' : '') + (n.i ? '<w:i/>' : '') + '</w:rPr>');
        case 'var': return all(list(n.e), VARIANT[n.k]);
        case 'frac': return '<m:f>' + (n.bar === false ? '<m:fPr>' + val('type', 'noBar') + '</m:fPr>' : '') + el('num', n.a, v) + el('den', n.b, v) + '</m:f>';
        case 'sqrt': return '<m:rad>' + (n.n ? '' : '<m:radPr>' + val('degHide', '1') + '</m:radPr>') + el('deg', n.n, v) + el('e', n.e, v) + '</m:rad>';
        case 'scr': {
          const e = el('e', n.b, v);
          if (n.sub && n.sup) return '<m:sSubSup>' + e + el('sub', n.sub, v) + el('sup', n.sup, v) + '</m:sSubSup>';
          return n.sub ? '<m:sSub>' + e + el('sub', n.sub, v) + '</m:sSub>' : '<m:sSup>' + e + el('sup', n.sup, v) + '</m:sSup>';
        }
        case 'lims': {
          let x = one(n.e, v);
          if (n.sub) x = '<m:limLow><m:e>' + x + '</m:e>' + el('lim', n.sub, v) + '</m:limLow>';
          if (n.sup) x = '<m:limUpp><m:e>' + x + '</m:e>' + el('lim', n.sup, v) + '</m:limUpp>';
          return x;
        }
        case 'acc': return '<m:acc><m:accPr>' + val('chr', n.ch) + '</m:accPr>' + el('e', n.e, v) + '</m:acc>';
        case 'bar': return '<m:bar><m:barPr>' + val('pos', n.pos) + '</m:barPr>' + el('e', n.e, v) + '</m:bar>';
        case 'brace': return '<m:groupChr><m:groupChrPr>' + val('chr', n.pos === 'top' ? '⏞' : '⏟') + val('pos', n.pos) + val('vertJc', n.pos === 'top' ? 'bot' : 'top') + '</m:groupChrPr>' + el('e', n.e, v) + '</m:groupChr>';
        case 'box': return '<m:borderBox>' + el('e', n.e, v) + '</m:borderBox>';
        case 'fence': return delim(n.l, n.r, n.c.map((x) => all(list(x), v)), n.sep);
        case 'mat': {
          const cols = Math.max(...n.rows.map((r) => r.length)), side = { l: 'left', c: 'center', r: 'right' };
          let mcs = '';
          for (let k = 0; k < cols; k++) mcs += '<m:mc><m:mcPr>' + val('count', '1') + val('mcJc', side[n.al === 'l' ? 'l' : n.al[k]] || 'center') + '</m:mcPr></m:mc>';
          const m = '<m:m><m:mPr><m:mcs>' + mcs + '</m:mcs></m:mPr>' + n.rows.map((r) => '<m:mr>' + r.map((x) => el('e', x, v)).join('') + '</m:mr>').join('') + '</m:m>';
          return n.l || n.r ? delim(n.l, n.r, [m]) : m;
        }
        case 'lines': return '<m:eqArr>' + n.rows.map((r) => '<m:e>' + r.map((x) => all(list(x), v)).join(run('&', '')) + '</m:e>').join('') + '</m:eqArr>';
        default: return '';
      }
    }
    return '<m:oMath>' + all(list(parse(tex).tree)) + '</m:oMath>';
  }

  // ---------------------------------------------------------------- OMML -> LaTeX
  const NAME = new Map();
  for (const map of [LETTERS, OPS, BIG]) for (const k in map) if (!NAME.has(map[k])) NAME.set(map[k], '\\' + k);
  for (const [c, t] of [['·', '\\cdot'], ['−', '-'], ['∗', '*'], ['⋅', '\\cdot'], ['µ', '\\mu'], ['⊥', '\\perp'], ['′', "'"], ['″', "''"], ['‴', "'''"], [':', ':'], ['‖', '\\|'], ['∣', '|'], ['⟨', '\\langle'], ['⟩', '\\rangle'], ['⌊', '\\lfloor'], ['⌋', '\\rfloor'], ['⌈', '\\lceil'], ['⌉', '\\rceil'], ['\u2061', ''], ['\u200b', ''], ['\u2062', ''],
    ['\u2009', '\\,'], ['\u2006', '\\,'], ['\u2005', '\\:'], ['\u2004', '\\;'], ['\u2002', '\\;'], ['\u00a0', '\\ '], ['\u2003', '\\quad'], [' ', '\\ ']]) NAME.set(c, t);
  const accName = {};
  for (const k of ['hat', 'tilde', 'bar', 'dot', 'ddot', 'dddot', 'vec', 'check', 'breve', 'acute', 'grave', 'mathring']) accName[ACC[k]] = k;
  Object.assign(accName, { '\u0304': 'bar', '¯': 'bar', '^': 'hat', '~': 'tilde', '→': 'vec', '˙': 'dot', '¨': 'ddot' });
  // une órdenes sin que \alpha y b queden \alphab
  const glue = (a, b) => (b === '' ? a : /\\[a-zA-Z]+$/.test(a) && /^[a-zA-Z]/.test(b) ? a + ' ' + b : a + b);
  const brace = (t) => '{' + t + '}';
  const escText = (x) => x.replace(/([\\{}%$#&_])/g, (c) => (c === '\\' ? '/' : '\\' + c));
  function fromOMML(node, X) {
    const kid = (n, t) => X.kid(n, 'm:' + t), valOf = (pr, t, d) => { const k = kid(pr, t); if (!k) return d; const v = X.attr(k, 'm:val'); return v == null ? X.attr(k, 'w:val') : v; };
    const on = (pr, t) => { const k = kid(pr, t); if (!k) return false; const v = valOf(pr, t); return v == null || !/^(0|off|false)$/.test(v); };
    const inside = (n) => (n ? n.c.reduce((s, c) => glue(s, conv(c)), '') : '');
    const kids = (n, t) => n.c.filter((c) => c.n === 'm:' + t);
    function chars(text, eq) {
      let out = '';
      for (const raw of text) {
        const c = raw.codePointAt(0) >= 0x1D400 && raw.codePointAt(0) <= 0x1D7FF ? raw.normalize('NFKC') : raw;
        const t = NAME.get(c);
        out = glue(out, t != null ? t : /[{}%$#_]/.test(c) ? '\\' + c : c === '&' ? (eq ? '&' : '\\&') : c === '\\' ? '\\setminus' : c);
      }
      return out;
    }
    let inArr = 0;
    const script = (n) => { const b = inside(kid(n, 'e')); return /^(.|\\[a-zA-Z]+|\\(mathrm|mathbf|mathbb|mathcal|boldsymbol|text)\{[^{}]*\})$/u.test(b) || b === '' ? (b === '' ? '{}' : b) : brace(b); };
    function conv(n) {
      if (typeof n === 'string') return '';
      const pr = kid(n, n.n.slice(2) + 'Pr');
      switch (n.n) {
        case 'm:r': {
          const text = X.kids(n).filter((c) => c.n === 'm:t' || c.n === 'w:t').map((c) => X.text(c)).join('');
          if (!text) return '';
          if (on(pr, 'nor')) return text.trim() ? '\\text' + brace(escText(text)) : '\\ ';
          const st = valOf(pr, 'sty', ''), scr = valOf(pr, 'scr', '');
          if (st === 'p' && !scr && /^[a-zA-ZÀ-ɏ]{2,}$/.test(text)) return FUNCS.includes(text) || LIMS.includes(text) ? '\\' + text : '\\mathrm' + brace(text);
          const wrap = { 'double-struck': 'mathbb', script: 'mathcal', fraktur: 'mathfrak', 'sans-serif': 'mathsf', monospace: 'mathtt' }[scr] || (st === 'b' ? 'mathbf' : st === 'bi' ? 'boldsymbol' : st === 'p' && /^[a-zA-Z]+$/.test(text) ? 'mathrm' : '');
          const t = chars(text, inArr > 0);
          return wrap && /\p{L}|\d/u.test(text) ? '\\' + wrap + brace(t) : t;
        }
        case 'm:f': { const a = inside(kid(n, 'num')), b = inside(kid(n, 'den')), type = valOf(pr, 'type', 'bar'); return type === 'noBar' ? '\\genfrac{}{}{0pt}{}' + brace(a) + brace(b) : type === 'lin' ? glue(a, '/' + b) : '\\frac' + brace(a) + brace(b); }
        case 'm:rad': { const d = inside(kid(n, 'deg')); return '\\sqrt' + (d && !on(pr, 'degHide') ? '[' + d + ']' : '') + brace(inside(kid(n, 'e'))); }
        case 'm:sSub': return script(n) + '_' + brace(inside(kid(n, 'sub')));
        case 'm:sSup': { const p = inside(kid(n, 'sup')); return script(n) + (/^'+$/.test(p) ? p : '^' + brace(p)); }
        case 'm:sSubSup': return script(n) + '_' + brace(inside(kid(n, 'sub'))) + '^' + brace(inside(kid(n, 'sup')));
        case 'm:sPre': { const a = inside(kid(n, 'sub')), b = inside(kid(n, 'sup')); return '{}' + (a ? '_' + brace(a) : '') + (b ? '^' + brace(b) : '') + inside(kid(n, 'e')); }
        case 'm:nary': {
          const c = valOf(pr, 'chr', '∫') || '∫', a = inside(kid(n, 'sub')), b = inside(kid(n, 'sup'));
          return glue((NAME.get(c) || c) + (a && !on(pr, 'subHide') ? '_' + brace(a) : '') + (b && !on(pr, 'supHide') ? '^' + brace(b) : ''), inside(kid(n, 'e')));
        }
        case 'm:func': { const f = inside(kid(n, 'fName')).trim(), e = inside(kid(n, 'e')); return glue(f, e); }
        case 'm:limLow': case 'm:limUpp': {
          const e = inside(kid(n, 'e')), l = brace(inside(kid(n, 'lim'))), low = n.n === 'm:limLow';
          if (/^\\(lim|max|min|sup|inf|limsup|liminf|underbrace\{.*\}|overbrace\{.*\})(_\{.*\})?$/.test(e)) return e + (low ? '_' : '^') + l;
          return '\\' + (low ? 'underset' : 'overset') + l + brace(e);
        }
        case 'm:acc': { const c = valOf(pr, 'chr', '\u0302'); return '\\' + (accName[c] || 'hat') + brace(inside(kid(n, 'e'))); }
        case 'm:bar': return '\\' + (valOf(pr, 'pos', 'bot') === 'top' ? 'overline' : 'underline') + brace(inside(kid(n, 'e')));
        case 'm:groupChr': { const c = valOf(pr, 'chr', '⏟'), e = brace(inside(kid(n, 'e'))); return c === '⏞' || c === '⏟' ? '\\' + (c === '⏞' ? 'overbrace' : 'underbrace') + e : (valOf(pr, 'pos', 'bot') === 'top' ? '\\overset' : '\\underset') + brace(chars(c)) + e; }
        case 'm:borderBox': return '\\boxed' + brace(inside(kid(n, 'e')));
        case 'm:d': {
          const l = valOf(pr, 'begChr', '('), r = valOf(pr, 'endChr', ')'), es = kids(n, 'e'), only = es.length === 1 && X.kids(es[0]).filter((c) => c.n !== 'm:ctrlPr');
          if (only && only.length === 1 && only[0].n === 'm:m') {
            const env = Object.keys(MATRIX).find((k) => /matrix$/.test(k) && k !== 'smallmatrix' && MATRIX[k][0] === l && MATRIX[k][1] === r);
            if (env) return table(only[0], env);
            if (l === '{' && !r) return table(only[0], 'cases');
          }
          if (only && only.length === 1 && only[0].n === 'm:eqArr' && l === '{' && !r) return arr(only[0], 'cases');
          if (only && only.length === 1 && only[0].n === 'm:f' && l === '(' && valOf(kid(only[0], 'fPr'), 'type', '') === 'noBar') return '\\binom' + brace(inside(kid(only[0], 'num'))) + brace(inside(kid(only[0], 'den')));
          const f = (c) => (c in FENCE_TEX ? FENCE_TEX[c] : c), sep = f(valOf(pr, 'sepChr', '|') || '');
          return glue(glue('\\left' + f(l), ' '.repeat(/[a-z]$/.test(f(l)) ? 1 : 0) + es.map(inside).join(' \\middle' + sep + ' ')), '\\right' + f(r)) + (/[a-z]$/.test(f(r)) ? ' ' : '');
        }
        case 'm:m': return table(n, 'matrix');
        case 'm:eqArr': return arr(n, 'aligned');
        case 'm:oMathPara': { const l = kids(n, 'oMath').map(inside); return l.length > 1 ? '\\begin{gathered}' + l.join(' \\\\ ') + '\\end{gathered}' : l[0] || ''; }
        case 'm:ctrlPr': case 'm:argPr': case 'w:del': case 'w:moveFrom': return '';
        default: return /Pr$/.test(n.n) ? '' : inside(n);
      }
    }
    const table = (n, env) => '\\begin{' + env + '}' + kids(n, 'mr').map((r) => kids(r, 'e').map(inside).join(' & ')).join(' \\\\ ') + '\\end{' + env + '}';
    const arr = (n, env) => { inArr++; const x = kids(n, 'e').map(inside); inArr--; return '\\begin{' + env + '}' + x.join(' \\\\ ') + '\\end{' + env + '}'; };
    return conv(node).trim();
  }

  // ---------------------------------------------------------------- LaTeX escrito como texto
  // fórmulas con sus delimitadores dentro de un texto: [{from, to, tex, display}]
  function find(text) {
    const out = [], re = /\$\$([\s\S]+?)\$\$|\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)|(^|[^\\$\w])\$(?![\s$])((?:[^$\\\n]|\\[\s\S])*?[^\s\\$])\$(?![\d$])/g;
    let m;
    while ((m = re.exec(text))) {
      const lead = m[4] || '', tex = (m[1] || m[2] || m[3] || m[5]).trim();
      // «$100 y $200» no es una fórmula
      const ok = m[5] == null || /[\\^_=<>{}]/.test(tex) || /^[a-zA-Z](\s*[-+*/,]\s*\w+)*$/.test(tex) || /^[a-zA-Z]['’]*\([\w\s,.+-]*\)$/.test(tex);
      if (ok && tex) out.push({ from: m.index + lead.length, to: m.index + m[0].length, tex, display: m[1] != null || m[2] != null });
      else re.lastIndex = m.index + lead.length + 1;
    }
    return out;
  }

  const alone = (p) => !!p && p.t === 'p' && p.runs.length === 1 && !!p.runs[0].o && p.runs[0].o.k === 'eq';
  // inserta una ecuación; con display, centrada en su propio párrafo. Devuelve dónde seguir escribiendo
  // (con next, siempre en el párrafo de debajo, que se crea si hace falta)
  function put(doc, sel, tex, display, next) {
    const O = PT.ops, R = PT.runs;
    let [at, to] = O.ordered(doc, sel);
    if (!O.same(at, to)) at = O.deleteRange(doc, at, to);
    const was = doc.block(at.id);
    if (display && at.off > 0) at = O.split(doc, at);
    const end = O.insertAtom(doc, O.caret(at), { k: 'eq', tex: clean(tex) });
    if (!display) return end;
    let after = null;
    if (next || end.off < R.len(doc.block(end.id).runs)) {
      after = O.split(doc, end);
      O.setPara(doc, [after.id], { al: was.al || null });
    }
    if (doc.headingLevel(doc.block(end.id))) O.applyStyle(doc, [end.id], 'normal');
    O.setPara(doc, [end.id], { al: 'center', ls: null, inF: null, inL: null, inR: null });
    return next ? after : end;
  }
  // convierte en ecuaciones el LaTeX escrito como texto en esos párrafos (o en todo el documento); devuelve cuántas
  function convert(doc, ids) {
    const O = PT.ops, only = ids && new Set(ids);
    let n = 0;
    for (const story of doc.stories()) {
      const list = doc.parasOf(story).filter((id) => (!only || only.has(id)) && doc.block(id).st !== 'code');
      const text = (id) => doc.paraText(id);
      for (let k = 0; k < list.length; k++) {
        // $$ … $$ o \\[ … \\] repartido en varios párrafos seguidos
        const open = /^\s*(\$\$|\\\[)/.exec(text(list[k]));
        if (open) {
          const close = open[1] === '$$' ? /\$\$\s*$/ : /\\\]\s*$/, rest = text(list[k]).slice(open[0].length);
          if (!rest.includes(open[1] === '$$' ? '$$' : '\\]')) {
            let j = k + 1;
            const box = doc.loc(list[k]).owner;
            while (j < list.length && j < k + 40 && doc.loc(list[j]).owner === box && !close.test(text(list[j])) && text(list[j]).trim() !== '') j++;
            if (j < list.length && doc.loc(list[j]).owner === box && close.test(text(list[j]))) {
              const tex = [rest, ...list.slice(k + 1, j).map(text), text(list[j]).replace(close, '')].map((x) => x.trim()).filter(Boolean).join('\n');
              if (tex) { put(doc, { a: { id: list[k], off: 0 }, h: { id: list[j], off: text(list[j]).length } }, tex, true); n++; k = j; continue; }
            }
          }
        }
        for (const f of find(text(list[k])).reverse()) {
          const all = !text(list[k]).slice(0, f.from).trim() && !text(list[k]).slice(f.to).trim();
          put(doc, { a: { id: list[k], off: all ? 0 : f.from }, h: { id: list[k], off: all ? text(list[k]).length : f.to } }, f.tex, f.display);
          n++;
        }
      }
    }
    return n;
  }

  PT.math = {
    parse, clean, alone, put, convert, toOMML, fromOMML, find,
    check: (tex) => parse(tex).bad,
    nameOf: (ch) => NAME.get(ch) || ch,
    toMathML(tex, display) {
      try { return '<math xmlns="http://www.w3.org/1998/Math/MathML"' + (display ? ' displaystyle="true"' : '') + '>' + mrow(parse(tex).tree) + '</math>'; } catch (e) { return esc(tex || ''); }
    },
    // texto lineal aproximado (para exportar a formatos sin ecuaciones)
    toText(tex) {
      const group = (n) => { const t = txt(n); return Array.from(t).length > 1 ? '(' + t + ')' : t; };
      const txt = (n) => {
        if (!n) return '';
        switch (n.t) {
          case 'row': return n.c.map(txt).join('');
          case 'o': return /[=<>≤≥≈≡→⇒+−±]/.test(n.x) ? ' ' + n.x + ' ' : n.x;
          case 'fn': return n.x + ' ';
          case 'sp': return ' ';
          case 'frac': return group(n.a) + '/' + group(n.b);
          case 'sqrt': return (n.n ? '(' + txt(n.n) + ')' : '') + '√' + group(n.e);
          case 'scr': case 'lims': return txt(n.b || n.e).trimEnd() + (n.sub ? '_' + group(n.sub) : '') + (n.sup ? (/^′+$/.test(txt(n.sup)) ? txt(n.sup) : '^' + group(n.sup)) : '') + ((n.b || n.e).t === 'fn' ? ' ' : '');
          case 'fence': return n.l + n.c.map(txt).join(n.sep || '') + n.r;
          case 'mat': return (n.l || '[') + n.rows.map((r) => r.map(txt).join(', ')).join('; ') + (n.r || (n.l === '{' ? '' : ']'));
          case 'lines': return n.rows.map((r) => r.map(txt).join('')).join('; ');
          case 'acc': case 'bar': case 'brace': case 'box': case 'var': return txt(n.e);
          default: return n.x || '';
        }
      };
      return txt(parse(tex).tree).replace(/\s+/g, ' ').trim();
    },
  };
})(typeof window !== 'undefined' ? window : globalThis);
