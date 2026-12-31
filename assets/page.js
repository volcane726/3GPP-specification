/* 3GPP 协议导航 — 协议页面渲染器
 * 读取 window.__PARTS__ (base64 docx) → docx-preview 渲染 → 公式 MathJax 排版 → 生成章节导航
 */
(function () {
  'use strict';

  var PARTS = window.__PARTS__ || [];
  var docEl = document.getElementById('doc');
  var tocEl = document.getElementById('toc');
  var statusEl = document.getElementById('status');
  var filterEl = document.getElementById('tocFilter');

  function fail(msg) {
    if (statusEl) { statusEl.textContent = '渲染失败: ' + msg; statusEl.classList.add('err'); statusEl.style.display = ''; }
    document.documentElement.setAttribute('data-render-done', 'error');
  }

  function b64ToU8(b64) {
    var bin = atob(b64);
    var n = bin.length;
    var u8 = new Uint8Array(n);
    for (var i = 0; i < n; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  }

  function setStatus(t) {
    if (!statusEl) return;
    if (t) { statusEl.textContent = t; statusEl.style.display = ''; }
    else statusEl.style.display = 'none';
  }

  function renderAll() {
    if (!PARTS.length) { fail('没有找到文档数据'); return; }
    var chain = Promise.resolve();
    PARTS.forEach(function (part, idx) {
      chain = chain.then(function () {
        setStatus('正在渲染文档 ' + (idx + 1) + ' / ' + PARTS.length + '：' + part.name + ' …');
        var host = document.createElement('div');
        host.className = 'doc-part';
        host.setAttribute('data-part', part.name);
        if (PARTS.length > 1) {
          var banner = document.createElement('div');
          banner.className = 'part-banner';
          banner.textContent = '分卷 ' + (idx + 1) + ' / ' + PARTS.length + ' · ' + part.name;
          docEl.appendChild(banner);
        }
        docEl.appendChild(host);
        var u8 = b64ToU8(part.data);
        part.data = null; // free memory
        var blob = new Blob([u8], { type: 'application/octet-stream' });
        return docx.renderAsync(blob, host, null, {
          className: 'docx',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true,
          useBase64URL: true
        });
      });
    });
    chain.then(function () {
      // MathJax 会把 <ms> 渲染成带引号的字符串，去掉引号
      var msList = docEl.querySelectorAll('math ms');
      for (var i = 0; i < msList.length; i++) {
        msList[i].setAttribute('lquote', '');
        msList[i].setAttribute('rquote', '');
      }
      if (window.MathJax && MathJax.typesetPromise) {
        setStatus('正在排版公式…');
        return MathJax.typesetPromise([docEl]);
      }
    }).then(function () {
      buildToc();
      setStatus('');
      document.documentElement.setAttribute('data-render-done', '1');
      window.__RENDER_DONE__ = true;
    }).catch(function (e) {
      fail(String(e && e.message ? e.message : e));
    });
  }

  /* ---------- 章节导航 ---------- */
  var headLinks = [];
  var headEls = [];      // [{id, el}] 与 headLinks 对应（不含被过滤隐藏的）
  var activeId = null;

  function buildToc() {
    var els = docEl.querySelectorAll('[class*="docx_heading"]');
    if (!els.length) {
      tocEl.innerHTML = '<div class="toc-empty">该文档没有可识别的章节标题</div>';
      return;
    }
    var items = [];
    var counter = 0;
    for (var i = 0; i < els.length; i++) {
      var el = els[i];
      var cls = el.className || '';
      var m = /docx_heading([1-6])/.exec(cls);
      var level = m ? parseInt(m[1], 10) : 1;
      var text = (el.textContent || '').replace(/\s+/g, ' ').trim();
      if (!text) continue;
      counter++;
      var id = 'sec-' + counter;
      el.id = id;
      items.push({ id: id, level: level, text: text, el: el });
    }
    var html = [];
    for (var j = 0; j < items.length; j++) {
      var it = items[j];
      html.push('<a class="toc-item lvl' + it.level + '" href="#' + it.id + '" data-id="' + it.id + '" title="' + escAttr(it.text) + '">' + escHtml(it.text) + '</a>');
    }
    tocEl.innerHTML = html.join('');
    headLinks = Array.prototype.slice.call(tocEl.querySelectorAll('.toc-item'));
    headEls = items.map(function (x) { return { id: x.id, el: x.el }; });

    tocEl.addEventListener('click', function (ev) {
      var a = ev.target.closest ? ev.target.closest('a.toc-item') : null;
      if (!a) return;
      ev.preventDefault();
      var id = a.getAttribute('data-id');
      var target = document.getElementById(id);
      if (target) {
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
        if (history.replaceState) { try { history.replaceState(null, '', '#' + id); } catch (e) { } }
      }
      setActive(id);
    });

    window.addEventListener('scroll', onScroll, { passive: true });
    onScroll();
  }

  function escHtml(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function escAttr(s) { return escHtml(s).replace(/"/g, '&quot;'); }

  function setActive(id) {
    if (id === activeId) return;
    activeId = id;
    for (var i = 0; i < headLinks.length; i++) {
      var a = headLinks[i];
      if (a.getAttribute('data-id') === id) a.classList.add('active'); else a.classList.remove('active');
    }
    var cur = tocEl.querySelector('.toc-item.active');
    if (cur) {
      var r = cur.getBoundingClientRect();
      var tr = tocEl.getBoundingClientRect();
      if (r.top < tr.top + 50) tocEl.scrollTop += (r.top - tr.top - 50);
      else if (r.bottom > tr.bottom - 30) tocEl.scrollTop += (r.bottom - tr.bottom + 30);
    }
  }

  var ticking = false;
  function onScroll() {
    if (ticking) return;
    ticking = true;
    window.requestAnimationFrame(function () {
      ticking = false;
      if (!headEls.length) return;
      var y = window.scrollY + 90;
      var ans = 0;
      for (var i = 0; i < headEls.length; i++) {
        var top = headEls[i].el.getBoundingClientRect().top + window.scrollY;
        if (top <= y) ans = i; else break;
      }
      setActive(headEls[ans].id);
    });
  }

  /* ---------- 侧栏筛选 ---------- */
  if (filterEl) {
    filterEl.addEventListener('input', function () {
      var q = filterEl.value.trim().toLowerCase();
      for (var i = 0; i < headLinks.length; i++) {
        var a = headLinks[i];
        var ok = !q || (a.textContent || '').toLowerCase().indexOf(q) >= 0;
        a.style.display = ok ? '' : 'none';
      }
    });
  }

  var btnTop = document.getElementById('btnTop');
  if (btnTop) {
    btnTop.addEventListener('click', function () {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });
  }

  renderAll();
})();
