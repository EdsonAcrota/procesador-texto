/* Acceso al único archivo de Word elegido durante esta sesión: abrirlo, comprobar el permiso y escribir en él mismo. */
(function (PT) {
  'use strict';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const MACRO = 'application/vnd.ms-word.document.macroEnabled.12';
  const id = 'procesador-texto';

  function checkVersion(source, file) {
    if (source.size !== file.size || source.lastModified !== file.lastModified) {
      throw new Error('El archivo cambió fuera de este programa y no se sobrescribió. Usa «Guardar como…» para conservar tu versión con otro nombre, o vuelve a abrirlo para ver los cambios externos.');
    }
  }

  // Consultar primero: requestPermission solo se llama si el permiso no sigue vigente.
  async function canWrite(handle) {
    const access = { mode: 'readwrite' };
    if (!handle.requestPermission) return true;
    if (handle.queryPermission && await handle.queryPermission(access) === 'granted') return true;
    PT.chrome.setSaveState('Autoriza la escritura en el aviso del navegador', true);
    return await handle.requestPermission(access) === 'granted';
  }

  // Los navegadores describen estos fallos en inglés y sin indicar qué hacer.
  function explain(err) {
    const text = {
      NotFoundError: 'El archivo ya no está en su ubicación. Usa «Guardar como…» para no perder los cambios.',
      NoModificationAllowedError: 'Otro programa tiene el archivo abierto. Ciérralo allí y pulsa Ctrl+S para reintentar.',
      InvalidStateError: 'El archivo cambió durante el guardado. Pulsa Ctrl+S para reintentar.',
      QuotaExceededError: 'No hay espacio suficiente en el disco. Libera espacio y pulsa Ctrl+S para reintentar.',
      SecurityError: 'Falta permiso para escribir en el archivo. Pulsa Ctrl+S para autorizarlo.',
      NotAllowedError: 'Falta permiso para escribir en el archivo. Pulsa Ctrl+S para autorizarlo.',
    }[err.name];
    return text ? new Error(text, { cause: err }) : err;
  }

  PT.disk = {
    // ¿el navegador permite escribir en el archivo elegido?
    direct: () => !window.AndroidText && !!window.showOpenFilePicker && !!window.showSaveFilePicker,

    async open() {
      if (this.direct()) {
        try {
          const [handle] = await window.showOpenFilePicker({
            id, multiple: false, excludeAcceptAllOption: true,
            types: [{ description: 'Documentos', accept: {
              [MIME]: ['.docx', '.dotx'], [MACRO]: ['.docm'], 'text/markdown': ['.md', '.markdown'], 'text/plain': ['.txt', '.text'],
              'text/html': ['.html', '.htm'], 'application/rtf': ['.rtf'], 'application/json': ['.json'],
            } }],
          });
          return { handle };
        } catch (err) {
          if (err.name !== 'SecurityError' && err.name !== 'NotSupportedError') throw err;
        }
      }
      return { file: await PT.ui.pickFile('.docx,.docm,.dotx,.md,.markdown,.txt,.text,.html,.htm,.rtf,.json') };
    },

    // archivo enlazado y su estado al leerlo; warning: motivo para no escribir nunca en él
    source: (handle, file, warning) => ({ handle, name: file.name, size: file.size, lastModified: file.lastModified, warning: warning || '', paused: '', saved: false }),
    isWord: (name) => /\.doc[xm]$/i.test(name),
    canAutosave: (source) => !!source && !!source.handle.createWritable && !source.warning && !source.paused,

    async permit(source) {
      if (source.warning) throw new Error(source.warning + '\nUsa «Guardar como…» con otro nombre para conservar el original.');
      let allowed;
      try { allowed = await canWrite(source.handle); } catch (err) { throw explain(err); }
      if (!allowed) throw new Error('No se concedió permiso para guardar en el archivo. Pulsa Ctrl+S para volver a intentarlo.');
      source.granted = true;
      return source;
    },

    // «Guardar como»: el navegador muestra su propio selector y pide confirmación si el archivo ya existe
    async choose(source, name, ext) {
      const handle = await window.showSaveFilePicker({
        id, suggestedName: name + '.' + ext, excludeAcceptAllOption: true,
        types: [ext === 'docm' ? { description: 'Documento de Word con macros', accept: { [MACRO]: ['.docm'] } } : { description: 'Documento de Word', accept: { [MIME]: ['.docx'] } }],
      });
      if (!handle.name.toLowerCase().endsWith('.' + ext)) throw new Error('Elige un nombre terminado en .' + ext + '.');
      if (source && await handle.isSameEntry(source.handle)) {
        if (source.warning) throw new Error(source.warning + '\nElige otro nombre para conservar el original.');
        return this.permit(source);
      }
      return this.permit(this.source(handle, await handle.getFile()));
    },

    async write(source, blob) {
      const handle = source.handle;
      let stream;
      try {
        checkVersion(source, await handle.getFile());
        // El navegador solo sustituye el original cuando close() termina bien.
        stream = await handle.createWritable({ mode: 'exclusive' });
        await stream.write(blob);
        checkVersion(source, await handle.getFile());
        await stream.close();
        const saved = await handle.getFile();
        if (saved.size !== blob.size) throw new Error('El archivo guardado no tiene el tamaño esperado. Pulsa Ctrl+S para reintentar.');
        Object.assign(source, { size: saved.size, lastModified: saved.lastModified, paused: '', saved: true });
      } catch (err) {
        try { if (stream) await stream.abort(); } catch (_) { /* el flujo ya se cerró */ }
        throw explain(err);
      }
    },
  };
})(window.PT);
