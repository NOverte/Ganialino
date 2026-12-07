(function () {
  'use strict';

  var DEFAULT_SECTION = 'console';

  var SECTION_TITLES = {
    console: 'Консоль',
    editor: 'Редактор',
    reference: 'Справочник BASIC',
    about: 'О MPM32',
    learn: 'Учебные материалы'
  };

  var navLinks = Array.prototype.slice.call(document.querySelectorAll('.nav-link'));
  var sections = Array.prototype.slice.call(document.querySelectorAll('.section'));

  // Консоль (общий модуль shared/console.js): мини-консоль на HomePage
  // и консоль на этой странице делят одну сессию — вывод, историю команд,
  // скорость и черновик ввода.
  var consoleApi = window.MPM32Console.createConsole({
    connection: document.getElementById('connection'),
    connectionText: document.getElementById('connectionText'),
    connectionDetail: document.getElementById('connectionDetail'),
    connectBtn: document.getElementById('connectBtn'),
    baudSelect: document.getElementById('baudSelect'),
    clearBtn: document.getElementById('clearBtn'),
    terminal: document.getElementById('terminal'),
    output: document.getElementById('output'),
    form: document.getElementById('inputForm'),
    input: document.getElementById('cmd')
  });

  // ---------------------------------------------------------- navigation
  function sectionFromHash() {
    var id = location.hash.replace(/^#/, '');
    return Object.prototype.hasOwnProperty.call(SECTION_TITLES, id) ? id : DEFAULT_SECTION;
  }

  function showSection(id, focus) {
    sections.forEach(function (section) {
      section.hidden = section.dataset.section !== id;
    });
    navLinks.forEach(function (link) {
      var active = link.dataset.section === id;
      link.classList.toggle('active', active);
      if (active) {
        link.setAttribute('aria-current', 'page');
      } else {
        link.removeAttribute('aria-current');
      }
    });
    document.title = 'МРМЗ-2 · ' + SECTION_TITLES[id];
    if (id === 'console') {
      consoleApi.scrollToBottom();
      if (focus) {
        consoleApi.focus();
      }
    }
  }

  window.addEventListener('hashchange', function () {
    showSection(sectionFromHash(), true);
  });

  // --------------------------------------------------------------- reference
  var refSearchInput = document.getElementById('refSearchInput');
  var refCatBtns = Array.prototype.slice.call(document.querySelectorAll('.ref-cat-btn'));
  var refCards = Array.prototype.slice.call(document.querySelectorAll('.ref-card'));
  var refEmptyMsg = document.getElementById('refEmptyMsg');
  var activeRefCat = 'all';

  function applyRefFilter() {
    if (!refCards.length) return;
    var query = refSearchInput ? refSearchInput.value.trim().toLowerCase() : '';
    var visibleCount = 0;

    refCards.forEach(function (card) {
      var catOk = activeRefCat === 'all' || card.getAttribute('data-ref-cat') === activeRefCat;
      var textOk = !query || card.textContent.toLowerCase().indexOf(query) !== -1;
      var show = catOk && textOk;
      card.hidden = !show;
      if (show) visibleCount++;
    });

    if (refEmptyMsg) {
      refEmptyMsg.hidden = visibleCount > 0;
    }
  }

  if (refSearchInput) {
    refSearchInput.addEventListener('input', applyRefFilter);
  }

  refCatBtns.forEach(function (btn) {
    btn.addEventListener('click', function () {
      activeRefCat = btn.getAttribute('data-ref-cat') || 'all';
      refCatBtns.forEach(function (b) {
        b.classList.toggle('active', b === btn);
      });
      applyRefFilter();
    });
  });

  // ---------------------------------------------------------------- init
  showSection(sectionFromHash(), false);
}());
