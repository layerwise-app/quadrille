/*
 * What people do before the app has loaded. It's sent inside the page and runs
 * at once, so it's plain JavaScript without imports. Typing goes into a field
 * in the first cell, and Enter, Tab, and the arrows move that field. The
 * editor takes all of it over when it's ready (src/editor/early.ts).
 */
(function () {
  var html = document.documentElement;
  if (/Mac|iPhone|iPad/.test(navigator.userAgent)) html.dataset.mac = '';

  window.quadrilleEarly = {
    now: null,
    begin: function (root, left, top, width, height) {
      var field = root.querySelector('textarea');
      var before = window.quadrilleEarly.now;
      if (before) before.end();
      if (!field) return;
      var cell = field.parentElement;
      var written = root.querySelector('[data-written]');
      var nameBox = root.querySelector('[data-name-box]');
      var isMouse = window.matchMedia('(pointer: fine)').matches;
      var home = 0;
      var used = false;
      var ended = false;
      var now = (window.quadrilleEarly.now = {
        cells: [],
        row: 0,
        column: 0,
        /* Pressed or dropped before the buttons worked */
        sample: null,
        file: null,
        /* An input method is putting a word together */
        composing: false,
        field: field,
        end: end
      });

      function use() {
        used = true;
        html.dataset.started = '';
      }
      function go(row, column) {
        now.row = Math.max(0, row);
        now.column = Math.max(0, column);
        cell.style.left = left + now.column * width + 'px';
        cell.style.top = top + now.row * height + 'px';
        if (now.column < 26)
          nameBox.textContent = String.fromCharCode(65 + now.column) + (now.row + 1);
      }
      function write(row, column, text) {
        now.cells.push({ row: row, column: column, text: text });
        var shown = document.createElement('span');
        shown.textContent = text;
        shown.style.left = left + column * width + 'px';
        shown.style.top = top + row * height + 'px';
        written.appendChild(shown);
      }
      function finish(row, column) {
        if (field.value) write(now.row, now.column, field.value);
        field.value = '';
        go(row, column);
      }

      function onKey(event) {
        if (event.isComposing || event.keyCode === 229) return;
        var key = event.key;
        if (event.metaKey || event.ctrlKey) {
          var open = document.querySelector('[data-open-file]');
          if (key.toLowerCase() === 'o' && open) {
            event.preventDefault();
            open.click();
          }
          return;
        }
        var back = event.shiftKey ? -1 : 1;
        if (key === 'Enter' && !event.altKey) {
          finish(now.row + back, home);
        } else if (key === 'Tab') {
          /* Nothing typed yet: Tab goes to the buttons, as on any page. */
          if (!used) return;
          finish(now.row, now.column + back);
        } else if (key === 'Escape') {
          field.value = '';
        } else if (key.startsWith('Arrow')) {
          finish(
            now.row + (key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0),
            now.column + (key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0)
          );
          home = now.column;
        } else return;
        event.preventDefault();
        event.stopPropagation();
      }
      function onCompose(event) {
        now.composing = event.type === 'compositionstart';
      }
      function onPaste(event) {
        var text = event.clipboardData.getData('text/plain').replace(/\r?\n$/, '');
        use();
        if (!/[\t\n]/.test(text)) return;
        event.preventDefault();
        field.value = '';
        text.split(/\r?\n/).forEach(function (line, r) {
          line.split('\t').forEach(function (value, c) {
            if (value) write(now.row + r, now.column + c, value);
          });
        });
      }
      /* The editor asks for the focus while it starts; typing goes on here. */
      function onBlur() {
        queueMicrotask(function () {
          var next = document.activeElement;
          if (!ended && (next === document.body || next.closest('[data-editor-host]')))
            field.focus({ preventScroll: true });
        });
      }
      function onPress(event) {
        var paper = event.target.closest('[data-paper]');
        if (!paper || event.target === field || event.button || !isMouse) return;
        event.preventDefault();
        field.focus({ preventScroll: true });
        if ('returning' in html.dataset) return;
        var box = paper.getBoundingClientRect();
        finish(
          Math.floor((event.clientY - box.top - top) / height),
          Math.floor((event.clientX - box.left - left) / width)
        );
        home = now.column;
      }
      function onChoose(event) {
        if (event.target.matches('[data-open-file]')) now.file = event.target.files[0] || null;
      }
      function onClick(event) {
        var button = event.target.closest('[data-sample]');
        if (button) now.sample = button.dataset.sample;
      }
      function onDrag(event) {
        if (!event.dataTransfer || event.dataTransfer.types.indexOf('Files') < 0) return;
        event.preventDefault();
        if (event.type === 'drop') now.file = event.dataTransfer.files[0] || null;
      }
      function end() {
        ended = true;
        field.removeEventListener('keydown', onKey);
        field.removeEventListener('input', use);
        field.removeEventListener('compositionstart', onCompose);
        field.removeEventListener('compositionend', onCompose);
        field.removeEventListener('paste', onPaste);
        field.removeEventListener('blur', onBlur);
        root.removeEventListener('mousedown', onPress);
        window.removeEventListener('click', onClick, true);
        window.removeEventListener('change', onChoose, true);
        window.removeEventListener('dragover', onDrag);
        window.removeEventListener('drop', onDrag);
        if (window.quadrilleEarly.now === now) window.quadrilleEarly.now = null;
      }

      field.addEventListener('keydown', onKey);
      field.addEventListener('input', use);
      field.addEventListener('compositionstart', onCompose);
      field.addEventListener('compositionend', onCompose);
      field.addEventListener('paste', onPaste);
      field.addEventListener('blur', onBlur);
      root.addEventListener('mousedown', onPress);
      window.addEventListener('click', onClick, true);
      window.addEventListener('change', onChoose, true);
      window.addEventListener('dragover', onDrag);
      window.addEventListener('drop', onDrag);
      /* React sometimes makes the page again instead of taking it over. */
      if (before) {
        before.cells.forEach(function (cell) {
          write(cell.row, cell.column, cell.text);
        });
        now.sample = before.sample;
        now.file = before.file;
        field.value = before.field.value;
        go(before.row, before.column);
      }
      if (isMouse && document.activeElement === document.body)
        field.focus({ preventScroll: true });
    }
  };
})();
