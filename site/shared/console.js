(function () {
  'use strict';

  var MAX_LINE_LENGTH = 80;
  var MAX_OUTPUT_LINES = 1000;
  var MAX_HISTORY = 100;
  var HAS_SERIAL = 'serial' in navigator;
  // Общая сессия консоли для HomePage (мини-консоль) и TerminalPage:
  // вывод, история команд, скорость и черновик ввода.
  var STORAGE_KEY = 'mpm32.console.v1';

  var STATUS_LABELS = {
    disconnected: 'Не подключено',
    connecting: 'Подключение…',
    connected: 'Подключено',
    error: 'Ошибка',
    unsupported: 'Недоступно'
  };

  function createConsole(options) {
    var els = {
      connection: options.connection,
      connectionText: options.connectionText,
      connectionDetail: options.connectionDetail,
      connectBtn: options.connectBtn,
      baud: options.baudSelect,
      clearBtn: options.clearBtn,
      terminal: options.terminal,
      output: options.output,
      form: options.form,
      cmd: options.input
    };

    var state = {
      status: 'disconnected',
      port: null,
      reader: null,
      closing: false,
      rxLine: null,       // незавершённая строка вывода устройства
      skipLF: false,      // предыдущий фрагмент закончился на CR
      history: [],
      historyIndex: -1,   // -1 = вводимый черновик
      draft: ''
    };

    var encoder = new TextEncoder();
    var saveTimer = null;

    function noop() {}

    // -------------------------------------------------- session storage
    function getStorage() {
      try {
        return window.localStorage;
      } catch (e) {
        try {
          return window.sessionStorage;
        } catch (e2) {
          return null;
        }
      }
    }

    function collectLines() {
      var lines = [];
      var children = els.output.children;
      for (var i = 0; i < children.length; i++) {
        var kind = String(children[i].className).replace(/^line\s*/, '') || 'sys';
        lines.push({ kind: kind, text: children[i].textContent });
      }
      return lines;
    }

    function saveSession() {
      var storage = getStorage();
      if (!storage) {
        return;
      }
      var data = {
        lines: collectLines(),
        history: state.history.slice(),
        baud: els.baud ? els.baud.value : '9600',
        draft: els.cmd ? els.cmd.value : '',
        savedAt: Date.now()
      };
      try {
        storage.setItem(STORAGE_KEY, JSON.stringify(data));
      } catch (e) {
        noop();
      }
    }

    function scheduleSave() {
      if (saveTimer) {
        return;
      }
      saveTimer = setTimeout(function () {
        saveTimer = null;
        saveSession();
      }, 250);
    }

    function loadSession() {
      var storage = getStorage();
      if (!storage) {
        return null;
      }
      var raw = null;
      try {
        raw = storage.getItem(STORAGE_KEY);
      } catch (e) {
        return null;
      }
      if (!raw) {
        return null;
      }
      try {
        var data = JSON.parse(raw);
        if (!data || !Array.isArray(data.lines)) {
          return null;
        }
        return data;
      } catch (e) {
        return null;
      }
    }

    function restoreSession(saved) {
      saved.lines.slice(-MAX_OUTPUT_LINES).forEach(function (line) {
        createLine(line.kind || 'sys', line.text || '');
      });
      trimOutput();
      if (Array.isArray(saved.history)) {
        state.history = saved.history.filter(function (item) {
          return typeof item === 'string';
        }).slice(-MAX_HISTORY);
      }
      if (els.baud && saved.baud) {
        var found = false;
        for (var i = 0; i < els.baud.options.length; i++) {
          if (els.baud.options[i].value === saved.baud) {
            found = true;
            break;
          }
        }
        if (found) {
          els.baud.value = saved.baud;
        }
      }
      if (typeof saved.draft === 'string' && els.cmd) {
        els.cmd.value = saved.draft;
      }
      scrollToBottom();
    }

    // ------------------------------------------------------------ terminal
    function isNearBottom() {
      return els.output.scrollHeight - els.output.scrollTop - els.output.clientHeight < 40;
    }

    function scrollToBottom() {
      els.output.scrollTop = els.output.scrollHeight;
    }

    function trimOutput() {
      while (els.output.childElementCount > MAX_OUTPUT_LINES) {
        els.output.firstElementChild.remove();
      }
    }

    function createLine(kind, text) {
      var line = document.createElement('div');
      line.className = 'line ' + kind;
      line.textContent = text;
      els.output.append(line);
      return line;
    }

    function printLine(kind, text) {
      var stick = isNearBottom();
      state.rxLine = null;
      createLine(kind, text);
      trimOutput();
      if (stick) {
        scrollToBottom();
      }
      scheduleSave();
    }

    function printLines(kind, lines) {
      lines.forEach(function (text) {
        printLine(kind, text);
      });
    }

    function clearOutput() {
      els.output.replaceChildren();
      state.rxLine = null;
      scheduleSave();
    }

    // Вывод устройства приходит кусками: дописываем в открытую строку,
    // новая строка создаётся только по переводу строки.
    function appendToOpenLine(text) {
      if (!state.rxLine) {
        state.rxLine = createLine('out', '');
      }
      state.rxLine.textContent += text;
    }

    function closeOpenLine() {
      if (!state.rxLine) {
        createLine('out', '');
      }
      state.rxLine = null;
    }

    function receive(text) {
      var stick = isNearBottom();
      if (state.skipLF && text.charAt(0) === '\n') {
        text = text.slice(1);
      }
      state.skipLF = text.charAt(text.length - 1) === '\r';
      text = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      // управляющие символы (кроме \n и \t) в консоль не выводим
      text = text.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
      text.split('\n').forEach(function (part, index) {
        if (index > 0) {
          closeOpenLine();
        }
        if (part) {
          appendToOpenLine(part);
        }
      });
      trimOutput();
      if (stick) {
        scrollToBottom();
      }
      scheduleSave();
    }

    // ------------------------------------------------------------ commands
    function pad(text, length) {
      while (text.length < length) {
        text += ' ';
      }
      return text;
    }

    var commands = {
      help: {
        description: 'список команд',
        run: function () {
          var lines = ['Команды консоли:'];
          Object.keys(commands).forEach(function (name) {
            lines.push('  ' + pad('/' + name, 13) + '— ' + commands[name].description);
          });
          lines.push('Остальной текст отправляется на устройство (печатный ASCII, до ' +
            MAX_LINE_LENGTH + ' символов).');
          printLines('sys', lines);
        }
      },
      connect: {
        description: 'подключить устройство',
        run: function () {
          connect();
        }
      },
      disconnect: {
        description: 'отключить устройство',
        run: function () {
          if (state.status === 'connected') {
            disconnect();
          } else {
            printLine('sys', 'Устройство не подключено.');
          }
        }
      },
      status: {
        description: 'состояние подключения',
        run: function () {
          var text = 'Состояние: ' + STATUS_LABELS[state.status];
          if (els.connectionDetail && els.connectionDetail.textContent) {
            text += ' · ' + els.connectionDetail.textContent;
          }
          printLine('sys', text);
        }
      },
      clear: {
        description: 'очистить консоль (Ctrl+L)',
        run: clearOutput
      }
    };

    function runLocal(text) {
      var name = text.slice(1).trim().toLowerCase().split(/\s+/)[0];
      printLine('in', '> ' + text);
      if (Object.prototype.hasOwnProperty.call(commands, name)) {
        commands[name].run();
      } else {
        printLine('err', 'Неизвестная команда: /' + name + '. Список команд: /help');
      }
    }

    function sendCommand(text) {
      printLine('in', '> ' + text);
      if (state.status !== 'connected') {
        printLine('err', 'Устройство не подключено. Нажмите «Подключить» или введите /connect.');
        return;
      }
      if (!/^[\x20-\x7E]*$/.test(text)) {
        printLine('err', 'Допустим только печатный ASCII: латиница, цифры и знаки.');
        return;
      }
      sendRaw(text).catch(function (error) {
        printLine('err', 'Ошибка передачи: ' + error.message);
      });
    }

    function handleInput(raw) {
      var text = raw.replace(/\s+$/, '');
      if (!text) {
        if (state.status === 'connected') {
          sendCommand('');
        }
        return;
      }
      if (state.history[state.history.length - 1] !== text) {
        state.history.push(text);
        if (state.history.length > MAX_HISTORY) {
          state.history.shift();
        }
        scheduleSave();
      }
      if (text.charAt(0) === '/') {
        runLocal(text);
      } else {
        sendCommand(text);
      }
    }

    function historyStep(direction) {
      if (!state.history.length) {
        return;
      }
      if (state.historyIndex === -1) {
        state.draft = els.cmd.value;
      }
      var next = state.historyIndex + direction;
      if (next < -1) {
        next = -1;
      }
      if (next > state.history.length - 1) {
        next = state.history.length - 1;
      }
      state.historyIndex = next;
      els.cmd.value = next === -1
        ? state.draft
        : state.history[state.history.length - 1 - next];
      els.cmd.setSelectionRange(els.cmd.value.length, els.cmd.value.length);
    }

    // ----------------------------------------------------- connection state
    function setStatus(status, detail) {
      state.status = status;
      if (els.connection) {
        els.connection.dataset.state = status;
        els.connection.title = detail || '';
      }
      if (els.connectionText) {
        els.connectionText.textContent = STATUS_LABELS[status];
      }
      if (els.connectionDetail) {
        els.connectionDetail.textContent = detail || '';
        els.connectionDetail.title = detail || '';
      }
      if (els.connectBtn) {
        els.connectBtn.textContent = status === 'connected' ? 'Отключить' : 'Подключить';
        els.connectBtn.disabled = status === 'connecting' || status === 'unsupported';
      }
      if (els.baud) {
        els.baud.disabled = status === 'connecting' || status === 'connected';
      }
    }

    // -------------------------------------------------------------- device
    function connect() {
      if (!HAS_SERIAL) {
        printLine('err', 'Web Serial API недоступен. Нужен Chrome или Edge и адрес https:// или http://localhost.');
        return;
      }
      if (state.status === 'connecting' || state.status === 'connected') {
        return;
      }
      var baudRate = parseInt(els.baud.value, 10) || 9600;
      setStatus('connecting');
      navigator.serial.requestPort().then(function (port) {
        return port.open({ baudRate: baudRate }).then(function () {
          return port;
        });
      }).then(function (port) {
        state.port = port;
        state.closing = false;
        state.rxLine = null;
        state.skipLF = false;
        state.reader = port.readable.getReader();
        setStatus('connected', baudRate + ' бод');
        printLine('sys', 'Устройство подключено (' + baudRate + ' бод).');
        pump(state.reader, new TextDecoder());
      }).catch(function (error) {
        if (error && error.name === 'NotFoundError') {
          setStatus('disconnected');
          printLine('sys', 'Подключение отменено: устройство не выбрано.');
        } else {
          setStatus('error', error.message);
          printLine('err', 'Не удалось подключиться: ' + error.message);
        }
      });
    }

    function disconnect() {
      if (!state.port || !state.reader) {
        return;
      }
      state.closing = true;
      // после cancel() чтение завершится и pump вызовет onDeviceClosed
      state.reader.cancel().catch(noop);
    }

    function pump(reader, decoder) {
      reader.read().then(function (result) {
        if (result.done) {
          onDeviceClosed(reader);
          return;
        }
        if (result.value) {
          receive(decoder.decode(result.value, { stream: true }));
        }
        pump(reader, decoder);
      }).catch(function (error) {
        onDeviceClosed(reader, error);
      });
    }

    function closePort() {
      var port = state.port;
      var reader = state.reader;
      state.port = null;
      state.reader = null;
      state.closing = false;
      if (!port) {
        return Promise.resolve();
      }
      try {
        reader.releaseLock();
      } catch (e) {
        noop();
      }
      return port.close().catch(noop);
    }

    function onDeviceClosed(reader, error) {
      if (state.reader !== reader) {
        return; // уже обработано
      }
      var requested = state.closing;
      closePort().then(function () {
        if (requested) {
          setStatus('disconnected');
          printLine('sys', 'Устройство отключено.');
        } else {
          setStatus('error', 'Соединение потеряно');
          printLine('err', 'Соединение с устройством потеряно' +
            (error && error.message ? ': ' + error.message : '') + '.');
        }
      });
    }

    function sendRaw(text) {
      var port = state.port;
      if (!port || !port.writable) {
        return Promise.reject(new Error('Устройство не подключено'));
      }
      var writer = port.writable.getWriter();
      return writer.write(encoder.encode(text + '\r\n')).then(function () {
        writer.releaseLock();
      }, function (error) {
        writer.releaseLock();
        throw error;
      });
    }

    // --------------------------------------------------------------- wiring
    els.form.addEventListener('submit', function (event) {
      event.preventDefault();
      var value = els.cmd.value;
      els.cmd.value = '';
      state.historyIndex = -1;
      state.draft = '';
      handleInput(value);
      scheduleSave();
    });

    els.cmd.addEventListener('keydown', function (event) {
      if (event.key === 'ArrowUp') {
        event.preventDefault();
        historyStep(1);
      } else if (event.key === 'ArrowDown') {
        event.preventDefault();
        historyStep(-1);
      } else if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'l') {
        event.preventDefault();
        clearOutput();
      }
    });

    els.terminal.addEventListener('click', function () {
      if (String(window.getSelection()) === '') {
        els.cmd.focus();
      }
    });

    if (els.clearBtn) {
      els.clearBtn.addEventListener('click', function () {
        clearOutput();
        els.cmd.focus();
      });
    }

    if (els.connectBtn) {
      els.connectBtn.addEventListener('click', function () {
        if (state.status === 'connected') {
          disconnect();
        } else {
          connect();
        }
      });
    }

    if (els.baud) {
      els.baud.addEventListener('change', scheduleSave);
    }

    els.cmd.addEventListener('input', scheduleSave);

    if (HAS_SERIAL) {
      navigator.serial.addEventListener('disconnect', function (event) {
        if (state.port && event.target === state.port) {
          onDeviceClosed(state.reader, new Error('устройство отключено от порта'));
        }
      });
    }

    window.addEventListener('pagehide', function () {
      if (saveTimer) {
        clearTimeout(saveTimer);
        saveTimer = null;
      }
      saveSession();
    });

    // ---------------------------------------------------------------- init
    els.cmd.maxLength = MAX_LINE_LENGTH;

    var saved = loadSession();
    if (saved) {
      restoreSession(saved);
      printLine('sys', 'Сессия консоли восстановлена. Устройство не подключено — нажмите «Подключить» или введите /connect.');
      if (HAS_SERIAL) {
        setStatus('disconnected');
      } else {
        setStatus('unsupported');
        printLine('err', 'Браузер не поддерживает Web Serial API. Откройте страницу в Chrome или Edge по https:// или http://localhost.');
      }
    } else {
      printLine('sys', 'МРМЗ-2 · консоль готова. Введите /help, чтобы увидеть список команд.');
      if (HAS_SERIAL) {
        setStatus('disconnected');
        printLine('sys', 'Нажмите «Подключить» или введите /connect.');
      } else {
        setStatus('unsupported');
        printLine('err', 'Браузер не поддерживает Web Serial API. Откройте страницу в Chrome или Edge по https:// или http://localhost.');
      }
    }

    return {
      focus: function () {
        els.cmd.focus();
      },
      scrollToBottom: scrollToBottom,
      clear: clearOutput,
      printLine: printLine
    };
  }

  window.MPM32Console = { createConsole: createConsole };
}());
