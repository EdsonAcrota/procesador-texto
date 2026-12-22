/* Se ejecuta solo en una copia temporal de la aplicación (tests/browser.py). */
window.addEventListener('load', async () => {
  const result = { checks: [], files: [] };
  const progress = document.body.appendChild(document.createElement('output'));
  progress.textContent = 'Inicio de las pruebas';
  // Evitar que el reloj virtual de --dump-dom se adelante a las lecturas y escrituras reales de archivos.
  const clock = setInterval(() => {}, 4);
  const PT = window.PT, a = PT.app, files = PT.files, O = PT.ops, ui = PT.ui;
  const wait = ms => new Promise(resolve => setTimeout(resolve, ms));
  const state = () => PT.chrome.els.save.textContent;
  const first = doc => doc.paraText(doc.parasOf('body')[0]);
  function check(name, value, expected) {
    if (JSON.stringify(value) !== JSON.stringify(expected)) {
      throw new Error(name + ': ' + JSON.stringify(value) + ' ≠ ' + JSON.stringify(expected));
    }
    result.checks.push(name);
    progress.textContent = name;
  }
  const message = () => document.querySelector('.dlg-msg')?.innerText;
  // escribe al final del primer párrafo, como al teclear
  function type(text) {
    const ed = a.bodyEditor, id = a.doc.parasOf('body')[0];
    ed.sel = O.caret({ id, off: a.doc.paraText(id).length });
    ed.exec('Escribir', () => O.insertText(a.doc, ed.sel, text));
  }
  function shortcut(key) {
    document.dispatchEvent(new KeyboardEvent('keydown', { key, code: 'Key' + key.toUpperCase(), ctrlKey: true, bubbles: true, cancelable: true }));
  }
  async function until(test, what) {
    for (let i = 0; i < 6000; i++) {
      if (test()) return;
      await wait(10);
    }
    throw new Error('No terminó: ' + what + ' · ' + state() + ' · ' + (message() || ''));
  }
  async function closeAlert(pattern) {
    await until(() => ui.dialogOpen(), 'aviso ' + pattern);
    const msg = message();
    if (!msg || !pattern.test(msg)) throw new Error('Aviso inesperado: ' + msg);
    document.querySelector('.dlg-foot .primary').click();
    await until(() => !ui.dialogOpen(), 'cerrar aviso');
  }
  async function answer(promise, accept) {
    await until(() => ui.dialogOpen(), 'confirmación');
    if (document.querySelector('.dlg-foot').children.length < 2) throw new Error('Falta confirmación: ' + message());
    document.querySelector(accept ? '.dlg-foot .primary' : '.dlg-foot button').click();
    return promise;
  }
  const decode = base64 => Uint8Array.from(atob(base64), c => c.charCodeAt(0));
  function encode(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192));
    return btoa(s);
  }
  const bytes = async handle => encode(new Uint8Array(await (await handle.getFile()).arrayBuffer()));
  const read = async handle => PT.docx.read(await (await handle.getFile()).arrayBuffer());
  async function put(folder, name, base64) {
    const handle = await folder.getFileHandle(name, { create: true });
    const stream = await handle.createWritable();
    await stream.write(decode(base64));
    await stream.close();
    return handle;
  }
  async function names(folder) {
    const entries = [];
    for await (const key of folder.keys()) entries.push(key);
    return entries.sort();
  }
  const closing = () => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })); // ¿avisa al cerrar?
  try {
    await until(() => a.doc && a.bodyEditor, 'arranque');
    const step = Number(new URLSearchParams(location.search).get('step') || 0);
    let folders = 0, downloads = [], destinations = 0;
    window.showDirectoryPicker = async () => { folders++; throw new Error('No se debe pedir carpeta'); };
    window.showSaveFilePicker = async () => { destinations++; throw new Error('Destino inesperado'); };
    ui.download = (blob, name) => { downloads.push([name, blob]); return true; };
    const labels = PT.chrome.menus()[0][1].map(item => item.label || '');
    check('menú de archivo', ['Abrir…', 'Guardar', 'Guardar como…'].every(l => labels.includes(l)), step !== 4);

    if (step === 0) {
      // Navegador que no puede escribir en los archivos (como Firefox).
      const save = window.showSaveFilePicker;
      window.showOpenFilePicker = window.showSaveFilePicker = undefined;
      ui.pickFile = async () => new File([decode(window.fixture)], 'Obra.docx');
      await files.open();
      check('abrir sin acceso directo', [a.source, first(a.doc), a.doc.meta.title], [null, 'Informe de obra', 'Obra']);
      check('explica que no puede guardar en el archivo', /no permite guardar en el mismo archivo/.test(document.getElementById('toast').innerText), true);
      type(' 1');
      await until(() => /navegador/.test(state()), 'biblioteca');
      check('sin acceso directo se guarda en la biblioteca', (await files.listDocs()).some(d => d.title === 'Obra'), true);
      shortcut('s');
      await until(() => downloads.length, 'descarga');
      check('Ctrl+S descarga una copia', downloads[0][0], 'Obra.docx');
      result.files.push([encode(new Uint8Array(await downloads[0][1].arrayBuffer())), 'Informe de obra 1']);
      downloads = [];
      window.showSaveFilePicker = save;
      window.showOpenFilePicker = async () => { throw new DOMException('', 'AbortError'); };
      await files.open();
      check('cancelar el selector', [first(a.doc), !!ui.dialogOpen()], ['Informe de obra 1', false]);
      ui.pickFile = async () => new File([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])], 'viejo.doc');
      window.showOpenFilePicker = undefined;
      const opening = files.open();
      await closeAlert(/\.doc antiguo/);
      await opening;
    } else if (step === 4) {
      check('Android sin guardado directo', [a.source, PT.disk.direct()], [null, false]);
      await files.openFile(new File([decode(window.fixture)], 'Obra.docx'));
      type(' 1');
      await until(() => state() === 'Guardado en este dispositivo', 'biblioteca de Android');
      check('Android autoguarda en la aplicación', (await files.listDocs()).some(d => d.title === 'Obra'), true);
      await files.save('docx');
      check('Android exporta con su selector', window.exported.name, 'Obra.docx');
      const sent = Uint8Array.from(window.exported.chunks.flatMap(c => Array.from(decode(c))));
      result.files.push([encode(sent), 'Informe de obra 1']);
    } else if (step === 5) {
      const shape = () => a.doc.body.map(b => (b.runs || []).map(r => r.o ? `[${r.o.tex || r.o.f}]` : r.x).join(''));
      const write = text => { for (const c of text) a.editor.typeText(c); };
      const tab = document.querySelector('#menubar [data-tab="Insertar"]');
      const press = () => { tab.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, cancelable: true, pointerType: 'mouse' })); tab.dispatchEvent(new MouseEvent('click', { bubbles: true, detail: 1 })); };
      const seen = () => [PT.ribbon.current, PT.chrome._menuOpen >= 0];
      press();
      check('un clic activa la pestaña sin desplegar la lista', seen(), ['Insertar', false]);
      press();
      tab.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, detail: 2 }));
      check('el doble clic despliega la lista', seen(), ['Insertar', true]);
      press();
      check('otro clic la cierra', seen(), ['Insertar', false]);
      a.settings.template = 'uni';
      await files.newDoc();
      check('documento nuevo con la plantilla predeterminada', [shape()[0], a.doc.meta.title], ['UNIVERSIDAD NACIONAL DE INGENIERÍA', 'Título del informe']);
      await until(() => document.querySelectorAll('.pt-hdr').length > 2, 'páginas');
      check('el encabezado sigue al capítulo', /1\. INTRODUCCIÓN/.test(document.querySelectorAll('.pt-hdr')[2].innerText), true);
      a.settings.template = 'blank';
      await files.newDoc();
      a.focusEditor(true);
      write('Con $x_1$ y $100. ');
      check('$…$ se convierte al cerrar', shape(), ['Con [x_1] y $100. ']);
      write('$$\\frac{a}{b}$$');
      write('Fin');
      check('$$…$$ va centrada en su línea', [shape(), a.doc.body[1].al], [['Con [x_1] y $100. ', '[\\frac{a}{b}]', 'Fin'], 'center']);
      check('se dibuja a tamaño completo', document.querySelectorAll('.pt-canvas math[displaystyle] mfrac').length, 1);
      a.run('undo'); a.run('undo');
      check('deshacer devuelve lo escrito', shape().length, 1);
      a.run('redo'); a.run('redo');
      a.doc.tx('t', () => PT.ops.insertText(a.doc, PT.ops.caret(a.doc.endPos('body')), ' \\(\\alpha\\)'));
      a.refresh();
      a.run('latexToEq');
      check('convertir el LaTeX pegado', shape()[2], 'Fin [\\alpha]');
      // al reabrir desde el navegador se conserva el .docx de partida
      await files.fromTemplate('uni');
      await a.saveNow();
      const id = files.currentId;
      await files.fromTemplate('blank');
      await files.openStored(id);
      check('la plantilla sobrevive al guardado en el navegador', !!a.doc.origin, true);
    } else {
      const folder = await navigator.storage.getDirectory();
      const name = 'Obra.docx';
      const handle = step === 1 ? await put(folder, name, window.fixture) : await folder.getFileHandle(name);
      let opens = 0, writes = 0, permissions = 0, queries = 0;
      const originalWrite = handle.createWritable.bind(handle);
      const counted = options => { writes++; return originalWrite(options); };
      handle.createWritable = counted;
      // Permiso simulado: el aviso real del navegador requiere una prueba manual.
      let access = 'prompt', reply = 'granted';
      handle.queryPermission = async () => { queries++; return access; };
      handle.requestPermission = async () => { permissions++; return (access = reply); };
      window.showOpenFilePicker = async () => { opens++; return [handle]; };
      const idle = () => !a.saving && !files.unsaved();
      const libraryBefore = (await files.listDocs()).length;
      shortcut('o');
      await until(() => a.source?.handle === handle, 'Ctrl+O');
      check('Ctrl+O directo sin pedir permiso', [opens, permissions, queries, writes, !!ui.dialogOpen()], [1, 0, 0, 0, false]);
      check('autoguardado visible', state(), 'Autoguardado activo en «Obra.docx»');

      if (step === 1) {
        await wait(1500);
        check('abrir no escribe', [writes, await bytes(handle) === window.fixture], [0, true]);
        const seen = new Set();
        const watch = new MutationObserver(() => seen.add(state()));
        watch.observe(PT.chrome.els.save, { childList: true, characterData: true, subtree: true });
        type(' A'); type('B'); await wait(200); type('C');
        check('aviso al cerrar con cambios pendientes', closing(), true);
        await until(idle, 'autoguardado');
        check('autoguardado agrupado', [permissions, writes, state()], [1, 1, 'Guardado en «Obra.docx»']);
        check('indicador', ['Guardado pendiente…', 'Guardando…'].every(t => seen.has(t)), true);
        watch.disconnect();
        check('se puede cerrar tras guardar', closing(), false);
        check('mismo archivo actualizado', first(await read(handle)), 'Informe de obra ABC');
        shortcut('s'); await wait(1200);
        check('sin reescritura innecesaria', [writes, state()], [1, 'Guardado en «Obra.docx»']);
        type('D'); shortcut('s');
        await until(idle, 'Ctrl+S');
        await wait(1500);
        check('Ctrl+S inmediato sin duplicar', [writes, first(await read(handle))], [2, 'Informe de obra ABCD']);
        let release;
        const gate = new Promise(resolve => { release = resolve; });
        handle.createWritable = async options => { writes++; if (writes === 3) await gate; return originalWrite(options); };
        type('E');
        await until(() => writes === 3, 'tercera escritura');
        type('F');
        await wait(1500);
        check('escrituras en serie', writes, 3);
        release();
        await until(idle, 'segunda parte');
        check('edición durante el guardado', [writes, permissions, first(await read(handle))], [4, 1, 'Informe de obra ABCDEF']);
        handle.createWritable = counted;
        // escribir sin parar no aplaza el guardado indefinidamente
        const before = writes;
        for (let i = 0; i < 40; i++) { type('.'); await wait(200); }
        check('guarda mientras se escribe seguido', writes > before && writes - before <= 4, true);
        await until(idle, 'ráfaga');
        a.run('undo');
        await files.open();
        check('reabrir con un guardado pendiente', [first(a.doc) === first(await read(handle)), !!ui.dialogOpen()], [true, false]);
        type(' fin');
        await until(idle, 'fin');
        check('sin copias en el navegador', [(await files.listDocs()).length, localStorage.getItem('pt.current')], [libraryBefore, null]);
        // versiones: solo si se piden, y al restaurar se sigue en el mismo archivo
        await files.saveVersion(a.doc, 'v1');
        const text = first(a.doc);
        type(' borrar');
        await until(idle, 'antes de restaurar');
        await files.restoreVersion((await files.listVersions()).find(v => v.name === 'v1').id);
        await until(idle, 'restaurar');
        check('restaurar una versión', [first(await read(handle)), a.source.handle === handle], [text, true]);
        result.files.push([await bytes(handle), text]);
        localStorage.setItem('prueba.texto', text);
        check('un solo archivo', await names(folder), [name]);
        // «Mis documentos» sigue funcionando y no toca el archivo
        await files.newDoc();
        check('documento nuevo sin archivo', [a.source, first(await read(handle))], [null, text]);
        type('Nota');
        await until(() => /navegador/.test(state()), 'biblioteca');
        check('la biblioteca se conserva', (await files.listDocs()).length, libraryBefore + 1);
        await files.open();
        check('las versiones siguen al reabrir', (await files.listVersions()).some(v => v.name === 'v1'), true);
      } else if (step === 2) {
        const text = localStorage.getItem('prueba.texto');
        check('reabrir tras reiniciar', first(a.doc), text);
        reply = 'denied';
        type('1');
        await until(() => !a.saving && a.source.paused, 'permiso denegado');
        type('2'); await wait(1800);
        check('permiso denegado sin insistir', [permissions, writes, first(a.doc), first(await read(handle)), !!ui.dialogOpen()], [1, 0, text + '12', text, false]);
        check('indica cómo reintentar', /^Sin guardar.*Ctrl\+S/.test(state()), true);
        check('aviso al cerrar sin permiso', closing(), true);
        await answer(files.newDoc(), false);
        check('cancelar no pierde los cambios', first(a.doc), text + '12');
        reply = 'granted';
        shortcut('s');
        await until(idle, 'reintento');
        check('reintentar con Ctrl+S', [permissions, writes, first(await read(handle))], [2, 1, text + '12']);
        // fallos de escritura
        const good = await bytes(handle);
        let aborted = false;
        handle.createWritable = async () => ({ async write() { throw new Error('Escritura interrumpida'); }, async abort() { aborted = true; } });
        type('3');
        await until(() => !a.saving && a.source.paused, 'fallo');
        check('un fallo conserva original y pantalla', [aborted, first(a.doc), await bytes(handle) === good, /interrumpida/.test(state())], [true, text + '123', true, true]);
        // corte real después de escribir una parte
        handle.createWritable = async options => {
          const stream = await originalWrite(options), write = stream.write.bind(stream);
          stream.write = async blob => { await write(blob.slice(0, 100)); throw new DOMException('', 'NoModificationAllowedError'); };
          return stream;
        };
        files.saveFile();
        await closeAlert(/Otro programa/);
        check('escritura parcial no altera el original', await bytes(handle) === good, true);
        // cambio externo a mitad de la escritura
        const kept = { ...a.source };
        handle.createWritable = async options => {
          const stream = await originalWrite({ ...options, mode: 'siloed' }), write = stream.write.bind(stream);
          stream.write = async blob => { await write(blob); await wait(20); await put(folder, name, window.fixture); };
          return stream;
        };
        files.saveFile();
        await closeAlert(/cambió fuera/);
        check('cambio externo durante la escritura', await bytes(handle) === window.fixture, true);
        await put(folder, name, good);
        const restored = await handle.getFile();
        a.source = { ...kept, size: restored.size, lastModified: restored.lastModified };
        handle.createWritable = counted;
        await files.saveFile();
        check('guardar tras los fallos', [idle(), permissions, first(await read(handle))], [true, 2, text + '123']);
        // cambio externo antes de guardar
        await put(folder, name, window.fixture);
        type('4');
        await until(() => !a.saving && a.source.paused, 'conflicto');
        check('respeta el cambio externo', [/cambió fuera/.test(state()), await bytes(handle) === window.fixture, first(a.doc)], [true, true, text + '1234']);
        let picks = 0, target = () => folder.getFileHandle('Mi versión.docx', { create: true });
        window.showSaveFilePicker = async o => { picks++; check('nombre sugerido', o.suggestedName, 'Obra.docx'); return target(); };
        await files.saveFile(true);
        check('Guardar como tras el conflicto', [picks, a.source.name, state(), await bytes(handle) === window.fixture], [1, 'Mi versión.docx', 'Guardado en «Mi versión.docx»', true]);
        type('5');
        await until(idle, 'autoguardado en la versión nueva');
        const mine = await folder.getFileHandle('Mi versión.docx');
        result.files.push([await bytes(mine), text + '12345'], [await bytes(handle), 'Informe de obra']);
        await folder.removeEntry('Mi versión.docx');
        type('6');
        await until(() => !a.saving && a.source.paused, 'archivo borrado');
        check('archivo borrado', /ya no está/.test(state()), true);
        await answer(files.open(), true);
        check('abrir otro descartando', [a.source.name, first(a.doc)], ['Obra.docx', 'Informe de obra']);
      } else if (step === 3) {
        // documento protegido: nunca se sobrescribe
        const locked = await put(folder, 'Protegido.docx', window.protectedFile);
        window.showOpenFilePicker = async () => [locked];
        const opening = files.open();
        await closeAlert(/protegido[^]*Guardar como/);
        await opening;
        type('1'); await wait(1800);
        check('protegido sin autoguardado', [await bytes(locked) === window.protectedFile, /^Cambios sin guardar/.test(state()), closing()], [true, true, true]);
        files.saveFile();
        await closeAlert(/protegido/);
        window.showSaveFilePicker = async () => locked;
        files.saveFile(true);
        await closeAlert(/otro nombre/);
        check('Guardar como no pisa el protegido', await bytes(locked) === window.protectedFile, true);
        await answer(files.newDoc(), true);
        // cambio que no se puede guardar en el archivo sin perder algo
        const sections = await put(folder, 'Secciones.docx', window.sections);
        window.showOpenFilePicker = async () => [sections];
        await files.open();
        a.doc.tx('Márgenes', () => a.doc.set(['page', 'mt'], 30));
        a.refresh();
        await until(() => a.source.paused, 'cambio rechazado');
        check('no escribe un cambio que estropearía el archivo', [/varias secciones/.test(state()), await bytes(sections) === window.sections], [true, true]);
        a.run('undo');
        files.saveFile();
        await until(idle, 'deshacer y guardar');
        check('deshacer permite volver a guardar', (await read(sections)).origin.sections, 2);
        // documento nuevo: Ctrl+S elige el archivo una vez y después se autoguarda
        await files.newDoc();
        type('Hola');
        let picks = 0;
        const fresh = () => folder.getFileHandle('Nuevo.docx', { create: true });
        window.showSaveFilePicker = async () => { picks++; return fresh(); };
        shortcut('s');
        await until(() => a.source && idle(), 'documento nuevo');
        type(' mundo');
        await until(idle, 'autoguardado del nuevo');
        check('documento nuevo en su archivo', [picks, first(await read(await fresh())), a.doc.meta.title], [1, 'Hola mundo', 'Nuevo']);
        a.doc.tx('Marca', () => a.doc.set(['page', 'wm'], { text: 'BORRADOR' }));
        a.refresh();
        await closeAlert(/marca de agua/);
        await until(idle, 'marca de agua');
        type('!'); await until(idle, 'tras el aviso');
        check('avisa una sola vez de lo que Word no guarda', !!ui.dialogOpen(), false);
        // otros formatos se abren como documento nuevo
        window.showOpenFilePicker = async () => [await put(folder, 'notas.md', btoa('# Notas'))];
        await files.open();
        check('Markdown no se sobrescribe', [a.source, first(a.doc)], [null, 'Notas']);
        // arrastrar un archivo
        const drop = new Event('drop', { bubbles: true, cancelable: true });
        const r = a.bodyView.paraEl(a.doc.parasOf('body')[0]).getBoundingClientRect();
        Object.assign(drop, { clientX: r.left + 5, clientY: r.top + 5, dataTransfer: { files: [await handle.getFile()], items: [{ kind: 'file', getAsFileSystemHandle: async () => handle }], getData: () => '' } });
        a.bodyEditor.onDrop(drop);
        await until(() => a.source?.handle === handle, 'arrastrar');
        check('arrastrar un .docx lo enlaza', state(), 'Autoguardado activo en «Obra.docx»');
        window.showSaveFilePicker = async () => { throw new DOMException('', 'AbortError'); };
        await files.saveFile(true);
        check('cancelar Guardar como', [a.source.name, state(), !!ui.dialogOpen()], ['Obra.docx', 'Autoguardado activo en «Obra.docx»', false]);
        destinations = 0;
      }
    }
    check('sin carpetas, destinos ni descargas automáticas', [folders, destinations, downloads.length], [0, 0, 0]);
    result.step = step;
  } catch (error) { result.error = error.stack || String(error); }
  const output = document.createElement('pre');
  output.id = 'results';
  output.textContent = JSON.stringify(result);
  document.body.appendChild(output);
  clearInterval(clock);
});
