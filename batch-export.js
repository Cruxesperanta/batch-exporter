/**
 * 批量导出课件（控制台脚本）
 *
 * 用途：在课程「课件」列表页，勾选课件卡片或附件行，自动完成
 *      打开 → 展开「查看文件」→ 按类型分流 → 保存
 *
 * 分流规则（先看扩展名，再决定要不要点进去）
 *  · 文档（pptx/pdf/docx/xlsx…）→ 点开 → 勾选「笔记模式」→ 取 PDF.js 字节 → 按原名存 PDF
 *  · 音视频/图片（mp4/mp3/jpg/png…）→ 跳过（暂不支持，原因见 README）
 *
 * 使用
 *  1. 先允许本站「自动下载」（否则第二个文件起会被浏览器拦）
 *  2. 整段粘贴到控制台，或在控制台跑文件选择器加载本文件
 *  3. 「全选课件」批量，或「点选模式」逐个点；点「开始下载」
 *
 * 说明
 *  · SPA 内跳转不会丢面板；整页刷新后需重跑一次
 *  · 同页面重复粘贴会自动拆掉旧实例，不会叠加样式
 */

(() => {
  const VERSION = 23;

  if (window.__batchExport && window.__batchExport.version === VERSION) {
    window.__batchExport.show();
    return;
  }
  // 拆旧实例：样式、残留标记、面板、横幅
  document.querySelectorAll('style').forEach(s => {
    if (/__hov|__picked/.test(s.textContent || '')) s.remove();
  });
  document.querySelectorAll('.__hov, .__picked')
    .forEach(e => e.classList.remove('__hov', '__picked'));
  document.documentElement.classList.remove('__pick');
  ['__pdfexport-style', '__pdfexport-panel', '__pdfexport-banner'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.remove();
  });
  [...document.body.children].forEach(el => {
    const st = (el.getAttribute && el.getAttribute('style') || '').replace(/\s/g, '');
    if (/z-index:214748364[67]/.test(st)) el.remove();
  });

  /* ================= 基础工具 ================= */

  const sleep = ms => new Promise(r => setTimeout(r, ms));

  const wait = async (probe, timeout = 20000, gap = 500) => {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      const v = probe();
      if (v) return v;
      if (stopFlag) return null;   // 点「停止」后所有等待立即退出
      await sleep(gap);
    }
    return null;
  };

  // 不要用 closest('li')：课件卡片常包在 <li> 里，会点到行容器导致跳页而不是展开。
  // 「查看文件」这类按钮由 Angular 指令接管，单发 .click() 不足以触发，
  // 要按 pointerdown → mousedown → mouseup → click 的顺序派发完整序列。
  const fire = el => {
    const o = { bubbles: true, cancelable: true, view: window };
    ['pointerdown', 'mousedown', 'mouseup', 'click'].forEach(t => {
      try { el.dispatchEvent(new MouseEvent(t, o)); } catch (e) {}
    });
  };

  // 优先在元素可见位置上做一次真实坐标点击，命中它最内层的子元素，模拟人手点击。
  const clickEl = el => {
    if (!el) return false;
    try { el.scrollIntoView({ block: 'center', inline: 'nearest' }); } catch (e) {}
    const r = el.getBoundingClientRect();
    if (r.width > 8 && r.height > 8) {
      for (const [fx, fy] of [[0.18, 0.35], [0.5, 0.5], [0.5, 0.15]]) {
        const hit = document.elementFromPoint(r.left + r.width * fx, r.top + r.height * fy);
        if (hit && el.contains(hit)) { fire(hit); return true; }
      }
    }
    fire(el.closest('button,a,label,[role="button"],[ng-click]') || el);
    return true;
  };

  // 文件名里 Windows 不允许的字符
  const safeName = n => String(n || 'document')
    .replace(/[\\/:*?"<>|\r\n\t]+/g, '_')
    .replace(/^\.+/, '')
    .slice(0, 150) || 'document';

  const toPdf = n => safeName((n || 'document').replace(/\.[^.]+$/, '') + '.pdf');

  const DOC_EXT = ['pdf', 'ppt', 'pptx', 'doc', 'docx', 'xls', 'xlsx', 'txt', 'md'];
  const MEDIA_EXT = ['mp4', 'webm', 'm4v', 'mov', 'mkv', 'mp3', 'm4a', 'wav', 'flac',
    'jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp', 'svg'];

  // 认附件靠“文本里带扩展名”，不依赖具体类名——同一平台不同页面的附件表结构并不一致
  const EXT_RE = new RegExp('\\.(' + DOC_EXT.concat(MEDIA_EXT, ['zip', 'rar', '7z']).join('|') +
    ')(?![a-z0-9])', 'i');

  const saveBlob = (data, name) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([data]));
    a.download = safeName(name);
    a.click();
    return a.download;
  };

  /* ================= 页面探测 ================= */

  const findViewer = () => {
    for (const f of document.querySelectorAll('iframe')) {
      try {
        const a = f.contentWindow.PDFViewerApplication;
        if (a && a.pdfDocument) return a;
      } catch (e) {}
    }
    const w = window.PDFViewerApplication;
    return w && w.pdfDocument ? w : null;
  };

  // 文字挂在元素自己的文本节点上才认，避免命中包着它的容器
  const byText = txt => [...document.querySelectorAll('label,button,a,span,div,li')]
    .find(e => e.offsetParent !== null &&
      e.textContent.trim() === txt &&
      [...e.childNodes].some(n => n.nodeType === 3 && n.textContent.trim() === txt));

  const isChecked = el => !!el.querySelector('.ivu-checkbox-checked') ||
    el.classList.contains('ivu-checkbox-checked');

  // 预览不一定是 .ivu-modal：笔记模式的编辑器是 note-s 的 iframe 叠加层，
  // 所以判据放宽成「有可见的 PDF 查看器 iframe / 弹窗 / 抽屉」
  const viewerFrame = () => {
    for (const f of document.querySelectorAll('iframe')) {
      try {
        const a = f.contentWindow.PDFViewerApplication;
        if (a && f.getClientRects().length > 0) return f;
      } catch (e) {}
    }
    return null;
  };

  const overlayOpen = () => {
    for (const sel of ['.ivu-modal', '.ivu-drawer', '.ant-modal-wrap', '.ant-modal']) {
      const m = document.querySelector(sel);
      if (m && m.getClientRects().length > 0) return true;
    }
    // PDF.js 也可能挂在主窗口而不是 iframe 里
    const w = window.PDFViewerApplication;
    if (w && w.pdfDocument) {
      const vc = document.querySelector('#viewerContainer, .pdfViewer');
      if (vc && vc.getClientRects().length > 0) return true;
    }
    return !!viewerFrame();
  };

  // 关闭入口实为贴在视口右上角、盖住 × 的隐藏 textarea（无 class/id，只能按位置和样式认）
  const hiddenTrap = () => {
    const direct = document.querySelector('body > textarea');
    if (direct) return direct;
    const ok = t => {
      const cs = getComputedStyle(t);
      return parseInt(cs.zIndex, 10) < 0 &&
        (cs.visibility === 'hidden' || parseFloat(cs.height) < 2);
    };
    const all = [...document.querySelectorAll('textarea')];
    return all.find(t => ok(t) && t.closest('.ant-modal, .ant-modal-wrap, .ivu-modal, .ivu-drawer')) ||
      all.find(ok) || null;
  };

  const findClose = () => {
    const ours = e => e.closest('#__pdfexport-panel, #__pdfexport-banner');
    const sel = '.ivu-modal-close, .ivu-drawer-close, .ant-modal-close, .ant-modal-close-x,' +
      ' button[aria-label="Close"], [class*="modal"] [class*="close"],' +
      ' [class*="drawer"] [class*="close"], [class*="close-btn"],' +
      ' [aria-label*="关闭"], [aria-label*="close"], [title*="关闭"], [title*="close"]';
    const hit = [...document.querySelectorAll(sel)]
      .find(e => !ours(e) && e.getClientRects().length > 0);
    if (hit) return hit;
    return [...document.querySelectorAll('button,i,span,div,a')]
      .find(e => {
        const t = (e.textContent || '').trim();
        return (t === '×' || t === '✕') && !ours(e) && e.getClientRects().length > 0;
      }) || null;
  };

  // 关预览窗：隐藏 textarea（实际盖住 × 的关闭入口）→ 关闭按钮 → Esc → 点遮罩
  const closePreview = async () => {
    if (!overlayOpen()) return false;
    const trap = hiddenTrap();
    if (trap) {
      fire(trap);
      try {
        trap.dispatchEvent(new Event('focusout', { bubbles: true }));
        trap.dispatchEvent(new Event('blur', { bubbles: false }));
      } catch (e) {}
      if (await wait(() => !overlayOpen(), 1500, 250)) return true;
    }
    const x = findClose();
    if (x) {
      clickEl(x);
      if (await wait(() => !overlayOpen(), 2500, 250)) return true;
    }
    try { document.activeElement && document.activeElement.blur(); } catch (e) {}
    ['keydown', 'keyup'].forEach(t => {
      try {
        document.body.dispatchEvent(new KeyboardEvent(t,
          { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true }));
      } catch (e) {}
    });
    if (await wait(() => !overlayOpen(), 1500, 250)) return true;
    const mask = document.querySelector('.ivu-modal-mask, .ivu-drawer-mask, .ant-modal-mask');
    if (mask) {
      fire(mask);
      if (await wait(() => !overlayOpen(), 1500, 250)) return true;
    }
    if (overlayOpen()) note('预览窗关不掉，请手动点 × （已完成的条目不受影响）');
    return false;
  };

  /* ================= 附件行 ================= */

  const rowText = row => String(row.textContent || '').replace(/\s+/g, ' ').trim();

  const extCount = s => (String(s || '').match(new RegExp(EXT_RE.source, 'gi')) || []).length;

  // 从承载扩展名的元素往上收到“整行”：父级出现第二个文件或明显是整张卡时就停
  const rowOf = el => {
    const base = (el.textContent || '').length;
    let n = el;
    for (let i = 0; i < 5 && n.parentElement; i++) {
      const p = n.parentElement;
      if (extCount(p.textContent) > 1) break;
      if ((p.textContent || '').length > base + 140) break;
      n = p;
    }
    return n;
  };

  // 根节点范围内所有附件行（按扩展名识别，不挑类名）。
  // 折叠态下行节点其实已在 DOM 里、只是 display:none，需要时可用 onlyVisible=false 连同隐藏行一起取。
  const attachmentEls = (root, onlyVisible = true) => {
    const seen = new Set();
    const out = [];
    [...root.querySelectorAll('*')].forEach(e => {
      if (e.children.length) return;
      if (onlyVisible && e.offsetParent === null) return;
      if (!EXT_RE.test(e.textContent || '')) return;
      const r = rowOf(e);
      if (seen.has(r)) return;
      seen.add(r);
      out.push(r);
    });
    return out;
  };

  // 优先读平台给的扩展名节点；退而求其次才用正则
  const rowExt = row => {
    const el = row.querySelector('[class*="file-extension"], [class*="fileExtension"], [class*="extension"]');
    if (el) {
      const t = el.textContent.trim().replace(/^\./, '').toLowerCase();
      if (/^[a-z0-9]{1,5}$/.test(t)) return t;
    }
    const m = rowText(row).match(EXT_RE);
    return m ? m[1].toLowerCase() : '';
  };

  const rowLabel = row => safeName(rowText(row).replace(/大小\s*[:：].*$/, '').trim());

  /* ================= 卡片 ================= */

  const TOGGLE = /^(查看文件|收起)$/;

  // 「查看文件」按钮可能带 <i>/<span> 图标，所以找的是“最内层、文字恰好等于标签”的元素
  const isToggleEl = e => TOGGLE.test(e.textContent.trim()) &&
    ![...e.children].some(c => TOGGLE.test(c.textContent.trim()));

  // 类名优先：整页扫 * 在点选悬停时会拖慢页面
  const byClassToggles = root =>
    [...root.querySelectorAll('[class*="expand-collapse-attachments"]')]
      .filter(e => e.getClientRects().length > 0 && TOGGLE.test(e.textContent.trim()));

  const togglesIn = root => {
    const hit = byClassToggles(root);
    if (hit.length) return hit;
    return [...root.querySelectorAll('*')]
      .filter(e => e.offsetParent !== null && isToggleEl(e));
  };

  const allToggles = () => {
    const hit = byClassToggles(document);
    if (hit.length) return hit;
    return [...document.querySelectorAll('*')]
      .filter(e => e.offsetParent !== null && isToggleEl(e));
  };

  // 卡片 = 「只含一个切换按钮」的最大祖先。
  // 取最大而非最小：有的行内层包裹恰含一个按钮，停在那里会把展开后的附件表留在框外。
  const cardOf = el => {
    let n = el ? el.parentElement : null;
    let best = null;
    for (let i = 0; i < 12 && n; i++) {
      if (n === document.body || n === document.documentElement) break;
      if (togglesIn(n).length !== 1) break;
      best = n;
      n = n.parentElement;
    }
    return best ? { root: best } : null;
  };

  const findCards = () => {
    const out = [];
    const seen = new Set();
    allToggles().forEach(t => {
      const c = cardOf(t);
      if (!c || seen.has(c.root)) return;
      seen.add(c.root);
      out.push(c);
    });
    return out;
  };

  // 平台会把「查看文件」重建为「收起」甚至换节点，所以运行时重找，不缓存引用
  const expand = async card => {
    if (!card.root || !card.root.isConnected) throw '卡片节点已失效，请重新勾选';

    // 该类名是这个展开指令的稳定标记，优先用它找按钮
    const toggleOf = () => [...card.root.querySelectorAll('[class*="expand-collapse-attachments"]')]
      .find(t => TOGGLE.test((t.textContent || '').trim())) ||
      togglesIn(card.root)[0] || null;
    const toggleText = () => { const t = toggleOf(); return t ? t.textContent.trim() : ''; };
    const shown = () => attachmentEls(card.root);
    const opened = () => shown().length > 0 || toggleText() === '收起';

    // 展开动画/异步渲染下，行是逐个出现的。等行数连续 1.2 秒不变再返回，
    // 否则可能只拿到第一行（比如先出来的 mp4），漏掉后面的文档。
    const settle = async () => {
      let last = -1;
      let stableAt = Date.now();
      const t0 = Date.now();
      while (Date.now() - t0 < 6000 && !stopFlag) {
        const n = shown().length;
        if (n !== last) { last = n; stableAt = Date.now(); }
        else if (n > 0 && Date.now() - stableAt > 900) break;
        await sleep(300);
      }
      return shown();
    };

    // 已展开过：若 DOM 里的行比显示出来的多，说明还有行没渲染完，等它稳定
    if (shown().length) {
      if (attachmentEls(card.root, false).length > shown().length) return await settle();
      return shown();
    }

    const t1 = toggleOf();
    if (!t1) throw '没找到该卡片的「查看文件」按钮';

    const before = new Set(attachmentEls(document.body));

    note('展开附件列表');
    fire(t1);
    let ok = await wait(opened, 8000);

    if (!ok && !stopFlag) {
      note('再次尝试展开');
      const t2 = toggleOf();
      if (t2) fire(t2);
      ok = await wait(opened, 8000);
    }

    const rowsNow = await settle();
    if (rowsNow.length) {
      const inDom = attachmentEls(card.root, false).length;
      console.log('[批量导出] 展开识别到', rowsNow.length, '行（卡片 DOM 内共', inDom, '行）：',
        rowsNow.map(r => rowExt(r) + ' ' + rowLabel(r)).join(' | '));
      if (inDom > rowsNow.length) {
        console.warn('[批量导出] 有', inDom - rowsNow.length, '行仍未显示，已跳过；如需处理请告知');
      }
      return rowsNow;
    }

    // 按钮已翻成「收起」但附件行还没显示：可能是异步拉列表，再等等
    if (ok) {
      await wait(() => shown().length > 0, 10000);
      if (shown().length) return shown();
    }

    // 兜底：隐藏行也在 DOM 里，指令对派发的事件同样响应
    const hidden = attachmentEls(card.root, false);
    if (hidden.length) { note('附件行仍隐藏，直接操作'); return hidden; }

    // 附件表可能渲染到卡片之外（弹层/新路由），用全页新增节点兜底
    const fresh = attachmentEls(document.body).filter(e => !before.has(e));
    if (fresh.length) return fresh;

    throw '展开失败：' + (ok
      ? '按钮已变「收起」，但附件行仍未显示（可能是异步加载太慢）'
      : '点击后按钮无变化（当前文本「' + (toggleText() || '空') + '」）') + '，卡片内 0 个附件节点';
  };

  /* ================= 两种导出 ================= */

  const guessName = app => {
    try {
      const u = app.url || app.documentUrl;
      if (u && !u.startsWith('blob:')) {
        const n = new URL(u).searchParams.get('name');
        if (n) return n;
      }
    } catch (e) {}
    try {
      const t = app.metadata && app.metadata.get && app.metadata.get('info/Title');
      if (t && String(t).trim()) return toPdf(String(t).trim());
    } catch (e) {}
    return toPdf((app.pdfDocument && app.pdfDocument.filename) || document.title);
  };

  const exportDoc = async row => {
    // 先关掉可能残留的预览，再记下旧文档，确保拿到的是这一份
    const prev = findViewer();
    const prevDoc = prev ? prev.pdfDocument : null;
    await closePreview();

    note('打开附件');
    clickEl(row);

    note('等待「笔记模式」按钮');
    const toggle = await wait(() => byText('笔记模式'), 25000);
    if (toggle && !isChecked(toggle)) { note('切换笔记模式'); clickEl(toggle); }

    note('等笔记模式的 PDF 就绪（站点转换，大文件慢）');
    const app = await wait(() => {
      const a = findViewer();
      return a && a.pdfDocument !== prevDoc ? a : null;
    }, 180000);
    if (!app) throw stopFlag ? '已停止' : '3 分钟内 PDF.js 没加载出文档（该文件可能不支持转换）';

    note('读取字节');
    const data = await app.pdfDocument.getData();
    const name = saveBlob(data, guessName(app));
    await closePreview();   // 读完立刻点叉关掉，别让查看器挡着下一项
    return name + '  ' + (data.length / 1048576).toFixed(1) + 'MB';
  };

  const processRow = async row => {
    const ext = rowExt(row);
    const label = rowLabel(row);
    const kind = MEDIA_EXT.includes(ext) ? 'media' : DOC_EXT.includes(ext) ? 'doc' : 'other';

    if (kind === 'other') return '⚠ 跳过（未知类型 ' + (ext || '无扩展名') + '）：' + label;

    // 音视频和图片暂不处理：预览常是整页视图或关不掉，会卡住整批
    if (kind === 'media') return '⏭ 跳过媒体（暂不支持）：' + label;

    if (stopFlag) return '— 已停止';

    try {
      return '✓ ' + await exportDoc(row);
    } catch (e) {
      if (stopFlag) return '— 已停止';
      throw e;
    } finally {
      await closePreview();
      await sleep(250);
    }
  };

  /* ================= 勾选与批处理 ================= */

  const picked = new Map();   // key -> { label, state, kind, el }
  let picking = false;
  let busy = false;
  let stopFlag = false;
  let seq = 0;
  let panel = null;
  let runBtn = null;

  const labelOf = s => (String(s || '').replace(/\s+/g, ' ').trim().slice(0, 34)) || '(空)';
  const nodeOf = rec => (rec.kind === 'card' ? rec.el.root : rec.el);

  const mark = rec => {
    const n = nodeOf(rec);
    if (n) { n.classList.remove('__hov'); n.classList.add('__picked'); }
  };
  const unmark = rec => { const n = nodeOf(rec); if (n) n.classList.remove('__picked'); };

  const addCard = card => {
    const label = labelOf(String(card.root.textContent || '')
      .replace(/查看文件|收起/g, ' ').split('章节/单元')[0]);
    const rec = { label, state: '待办', kind: 'card', el: card };
    picked.set('c' + (seq++), rec);
    mark(rec);
  };

  const addRow = row => {
    const rec = { label: labelOf(rowText(row)), state: '待办', kind: 'row', el: row };
    picked.set('r' + (seq++), rec);
    mark(rec);
  };

  const removeKey = key => {
    if (busy) return;
    const rec = picked.get(key);
    if (rec) unmark(rec);
    picked.delete(key);
    render();
  };

  const clearAll = () => {
    if (busy) { setStatus('正在下载，先停止或等结束再清空'); return; }
    picked.forEach(unmark);
    picked.clear();
    render();
  };

  // 关窗/翻页都可能让行节点被平台重建，按文本重新找回来（可见的优先）
  const findRowByLabel = (label, onlyVisible) =>
    attachmentEls(document.body, onlyVisible)
      .find(r => labelOf(rowText(r)) === label) || null;

  const runOne = async rec => {
    if (rec.kind === 'row') {
      let row = findRowByLabel(rec.label, true) ||
        (rec.el && rec.el.isConnected ? rec.el : null) ||
        findRowByLabel(rec.label, false);
      if (row && row.offsetParent === null) {
        // 卡片被折回去了：先展开，再按文本重找一次可见行
        const card = cardOf(row);
        if (card) { try { await expand(card); } catch (e) {} }
        row = findRowByLabel(rec.label, true) || row;
      }
      if (!row) throw '附件行已失效（页面已刷新或折叠），请重新点选';
      if (row.offsetParent === null) throw '附件行被折叠且展开失败，请手动展开后重试';
      rec.el = row;
      return processRow(row);
    }

    const rows = await expand(rec.el);
    if (!rows.length) throw '展开后没有附件行';

    const out = [];
    for (const row of rows) {
      if (stopFlag) break;
      try { out.push(await processRow(row)); }
      catch (e) { out.push('✗ ' + (e.message || e)); }
    }
    if (stopFlag) return out.length ? out.join(' │ ') + ' │ — 已停止' : '— 已停止';
    if (!out.length) return '⚠ 没有可处理的附件';

    // 收尾：把这张卡重新折回去，页面保持干净，下一张也不会被撑开顶到别处
    const t = [...rec.el.root.querySelectorAll('[class*="expand-collapse-attachments"]')]
      .find(e => e.textContent.trim() === '收起');
    if (t) { fire(t); await sleep(300); }
    return out.join(' │ ');
  };

  const setStatus = t => {
    const el = panel && panel.querySelector('[data-status]');
    if (el) el.textContent = t;
  };

  // 进度：大文件转码可能好几分钟，界面必须一直有变化，否则看起来像卡死
  let progress = '';
  let ticker = null;
  let tickStart = 0;
  let tickLabel = '';
  let currentRec = null;

  const note = s => { progress = s; };

  const stopTick = () => { if (ticker) { clearInterval(ticker); ticker = null; } };

  const beginTick = label => {
    stopTick();
    tickLabel = label;
    tickStart = Date.now();
    progress = '';
    ticker = setInterval(() => {
      const s = Math.round((Date.now() - tickStart) / 1000);
      const txt = (progress ? progress + ' · ' : '处理中 · ') + s + 's';
      setStatus(tickLabel + '  ' + txt);
      if (currentRec && busy) { currentRec.state = txt; render(); }
    }, 1000);
  };

  const runBatch = async () => {
    if (busy) { setStatus('已在运行中，先等它结束或点「停止」'); return; }
    if (!picked.size) { setStatus('清单为空：先「全选课件」或开启「点选模式」'); return; }

    busy = true;
    stopFlag = false;
    if (runBtn) runBtn.disabled = true;

    // 直接用记录对象本身跑：中途改清单也改不掉正在跑的这一批
    const recs = [...picked.values()];
    const st = r => String(r.state || '').trim();
    const st0 = s => /^✓/.test(s) ? 'ok' : /^[⏭⚠]/.test(s) ? 'skip' : /^✗/.test(s) ? 'fail' : 'pend';
    let fatal = '';
    try {
      for (let i = 0; i < recs.length; i++) {
        if (stopFlag) break;
        const rec = recs[i];
        if (!rec) continue;

        // 秒表先起，再把可能很慢的关窗放到后面，界面才不会看起来没反应
        currentRec = rec;
        beginTick(`(${i + 1}/${recs.length}) ${rec.label}`);
        const t0 = Date.now();
        console.log('[批量导出] 开始：', i + 1, '/', recs.length, rec.label, '(' + rec.kind + ')');

        try {
          // 上一项的预览/播放器没关干净的话先关掉，再开下一项
          await closePreview();
          rec.state = await runOne(rec);
        } catch (e) {
          rec.state = stopFlag ? '— 已停止' : '✗ ' + (e.message || e);
          console.warn('[批量导出] 失败：', rec.label, e);
        }
        rec.outcome = st0(rec.state);

        stopTick();
        console.log('[批量导出] 结果：', rec.label, '→', rec.state,
          '(' + Math.round((Date.now() - t0) / 1000) + 's)');
        currentRec = null;
        render();
        await sleep(300);
      }
    } catch (e) {
      fatal = e.message || String(e) || '未知异常';
      console.error('[批量导出] 异常', e);
    } finally {
      stopTick();
      currentRec = null;
      busy = false;
      if (runBtn) runBtn.disabled = false;
    }

    // 没收尾的条目（中途停止、异常跳出）统一标出来，别让秒表文字混进统计；
    // 已经有结果的条目一律不动，防止把 ✓ 覆盖成「未完成」
    // 只给这一批自己的记录收尾；运行期间新加入的条目保持原样
    const vals = recs;
    vals.forEach(r => {
      if (!/^[✓✗⏭⚠—]/.test(st(r))) {
        r.state = stopFlag ? '— 已停止' : '— 未处理';
      }
      if (!r.outcome) r.outcome = st0(st(r));
    });
    stopFlag = false;
    render();

    const okN = vals.filter(r => r.outcome === 'ok').length;
    const skipN = vals.filter(r => r.outcome === 'skip').length;
    const failN = vals.filter(r => r.outcome === 'fail').length;
    const pendN = vals.filter(r => r.outcome === 'pend').length;
    console.log('[批量导出] 结束明细：',
      vals.map(r => r.label + '=' + st(r) + '[' + r.outcome + ']').join(' | '));
    console.log('[批量导出] 统计：成功', okN, '跳过', skipN, '失败', failN,
      '未完成', pendN, '共', vals.length);

    if (fatal) {
      setStatus(`中断：${fatal}（成功 ${okN}，跳过 ${skipN}，失败 ${failN}，未完成 ${pendN}）`);
      return;
    }
    setStatus(`结束：成功 ${okN}，跳过 ${skipN}，失败 ${failN}，未完成 ${pendN}（共 ${vals.length}）`);
  };

  /* ================= 点选模式 ================= */

  const style = document.createElement('style');
  style.id = '__pdfexport-style';
  style.textContent = `.__pick body,.__pick *{cursor:crosshair!important}
    .__hov{outline:2px dashed #1a73e8!important;outline-offset:-2px}
    .__picked{outline:2px solid #1a73e8!important;outline-offset:-2px}
    #__pdfexport-panel button:disabled{opacity:.45;cursor:not-allowed}`;
  document.head.appendChild(style);

  const banner = document.createElement('div');
  banner.id = '__pdfexport-banner';
  banner.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:2147483646;' +
    'background:#1a73e8;color:#fff;padding:8px 16px;font:600 13px system-ui;' +
    'display:none;justify-content:space-between;align-items:center';
  banner.innerHTML = '<span>点选模式：单击课件名称或附件行加入清单，再点一次取消</span>' +
    '<button style="padding:3px 12px;border:0;border-radius:4px;background:#fff;' +
    'color:#1a73e8;cursor:pointer">退出点选</button>';
  document.body.appendChild(banner);

  // 点到的元素归一成两种条目：一行附件，或一张课件卡片
  const classifyPick = node => {
    const row = node.closest && node.closest('.file-name-row');
    if (row) return { kind: 'row', el: row };

    const t = (node.textContent || '').trim();
    const leafish = ![...node.children].some(c => EXT_RE.test(c.textContent || ''));
    if (leafish && t.length < 120 && EXT_RE.test(t)) {
      return { kind: 'row', el: rowOf(node) };
    }

    const card = cardOf(node);
    return card ? { kind: 'card', el: card } : null;
  };

  let hovered = null;
  const setHover = node => {
    if (node === hovered) return;
    if (hovered) hovered.classList.remove('__hov');
    hovered = node;
    if (hovered) hovered.classList.add('__hov');
  };

  // 悬停探测做个节流：每次 mouseover 都解析会明显拖慢页面滚动与点击
  let hoverT = 0, lastTarget = null;
  document.addEventListener('mouseover', e => {
    if (!picking) return;
    const t = e.target;
    if (panel.contains(t) || banner.contains(t)) return;
    if (t === lastTarget) return;
    lastTarget = t;
    clearTimeout(hoverT);
    hoverT = setTimeout(() => {
      if (!picking) return;
      const hit = classifyPick(t);
      setHover(hit ? (hit.kind === 'row' ? hit.el : hit.el.root) : null);
    }, 40);
  }, true);

  document.addEventListener('click', e => {
    if (!picking) return;
    // 批处理自己派发的合成点击必须放行，否则展开按钮和附件行全会被拦掉
    if (!e.isTrusted) return;
    if (panel.contains(e.target) || banner.contains(e.target)) return;
    if (busy) {
      e.preventDefault();
      e.stopPropagation();
      setStatus('正在下载，结束后再调整清单');
      return;
    }
    const hit = classifyPick(e.target);
    if (!hit) return;
    e.preventDefault();
    e.stopPropagation();
    setHover(null);

    const found = [...picked].find(([, r]) => nodeOf(r) === nodeOf(hit));
    if (found) removeKey(found[0]);
    else {
      if (hit.kind === 'row') addRow(hit.el);
      else addCard(hit.el);
      render();
    }
  }, true);

  banner.querySelector('button').onclick = () => setPick(false);

  const setPick = on => {
    picking = on;
    document.documentElement.classList.toggle('__pick', on);
    banner.style.display = on ? 'flex' : 'none';
    if (hovered) { hovered.classList.remove('__hov'); hovered = null; }
    if (on) {
      // 回到点选时，按清单重新画出已选项的框
      picked.forEach(mark);
    } else {
      // 退出点选就把页面上的框全部撤掉；清单里的条目不受影响
      document.querySelectorAll('.__hov, .__picked')
        .forEach(e => e.classList.remove('__hov', '__picked'));
    }
    const b = panel.querySelector('[data-pick]');
    if (b) {
      b.style.background = on ? '#ea4335' : '#5f6368';
      b.textContent = on ? '点选中' : '点选模式';
    }
  };

  /* ================= 面板 ================= */

  const render = () => {
    if (!panel) return;
    const list = panel.querySelector('[data-list]');
    list.innerHTML = '';
    if (!picked.size) {
      list.innerHTML = '<div style="opacity:.6;padding:6px 0">' +
        '清单为空：点「全选课件」，或开启「点选模式」逐一点选</div>';
    }
    picked.forEach((rec, key) => {
      const row = document.createElement('div');
      row.style.cssText = 'display:flex;gap:8px;align-items:center;padding:2px 0';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = true;
      cb.onchange = () => removeKey(key);

      const t = document.createElement('span');
      t.textContent = rec.label;
      t.title = rec.label;
      t.style.cssText = 'flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap';

      const s = document.createElement('span');
      s.textContent = rec.state;
      s.title = rec.state;
      s.style.cssText = 'max-width:250px;overflow:hidden;text-overflow:ellipsis;' +
        'white-space:nowrap;font:11px ui-monospace,Consolas;color:' +
        (rec.state[0] === '✓' ? '#34a853'
          : rec.state[0] === '✗' ? '#ea4335'
            : rec.state[0] === '⚠' ? '#fbbc04' : '#9aa0a6');

      row.append(cb, t, s);
      list.appendChild(row);
    });
    panel.querySelector('[data-count]').textContent = picked.size;
  };

  const build = () => {
    panel = document.createElement('div');
    panel.id = '__pdfexport-panel';
    panel.style.cssText = 'position:fixed;top:60px;right:14px;width:min(420px,calc(100vw - 28px));' +
      'z-index:2147483647;background:#202124;color:#e8eaed;border:1px solid #5f6368;' +
      'border-radius:8px;font:12px/1.6 system-ui;box-shadow:0 6px 24px rgba(0,0,0,.5)';

    const head = document.createElement('div');
    head.style.cssText = 'display:flex;justify-content:space-between;padding:8px 10px;' +
      'background:#303134;border-radius:8px 8px 0 0;cursor:move;font-weight:600';
    head.innerHTML = '<span>批量导出 <b data-count>0</b> 项</span>' +
      '<span data-close style="cursor:pointer;padding:0 6px;line-height:1">×</span>';
    head.querySelector('[data-close]').onclick = () => { panel.style.display = 'none'; };

    const bar = document.createElement('div');
    bar.style.cssText = 'display:flex;gap:6px;padding:8px 10px;flex-wrap:wrap';
    const mk = (txt, bg, fn, attr) => {
      const b = document.createElement('button');
      b.textContent = txt;
      if (attr) b.dataset[attr] = '';
      b.style.cssText = 'padding:4px 10px;border:0;border-radius:4px;cursor:pointer;' +
        'color:#fff;font:600 12px system-ui;background:' + bg;
      b.onclick = fn;
      bar.appendChild(b);
      return b;
    };
    mk('全选课件', '#1a73e8', () => {
      if (busy) { setStatus('正在下载，结束后再选择'); return; }
      const have = new Set([...picked.values()].map(nodeOf));
      let add = 0;
      findCards().forEach(c => { if (!have.has(c.root)) { addCard(c); add++; } });
      setStatus(add ? `已加入 ${add} 张卡片` : '没有新的卡片可加入（不会重复）');
      render();
    });
    mk('点选模式', '#5f6368', () => setPick(!picking), 'pick');
    mk('清空', '#5f6368', clearAll);
    runBtn = mk('开始下载', '#34a853', runBatch);
    mk('停止', '#ea4335', () => {
      stopFlag = true;
      setStatus('正在停止…当前步骤会立即退出');
    });

    const list = document.createElement('div');
    list.dataset.list = '';
    list.style.cssText = 'max-height:320px;overflow:auto;padding:0 10px 8px';

    const tip = document.createElement('div');
    tip.style.cssText = 'padding:6px 10px;border-top:1px solid #3c4043;color:#9aa0a6;' +
      'border-radius:0 0 8px 8px';
    tip.innerHTML = '<div data-status>就绪</div>' +
      '<div style="opacity:.75">「全选课件」= 每张卡展开并处理全部附件；' +
      '「点选模式」= 只处理点中的那一行。只下文档；音视频和图片暂不支持，会跳过。</div>';

    panel.append(head, bar, list, tip);
    document.body.appendChild(panel);

    let drag = null;
    head.addEventListener('mousedown', e => {
      if (e.target.hasAttribute('data-close')) return;
      const r = panel.getBoundingClientRect();
      drag = { dx: e.clientX - r.left, dy: e.clientY - r.top };
    });
    window.addEventListener('mousemove', e => {
      if (!drag) return;
      panel.style.left = e.clientX - drag.dx + 'px';
      panel.style.top = e.clientY - drag.dy + 'px';
      panel.style.right = 'auto';
    });
    window.addEventListener('mouseup', () => { drag = null; });

    render();
  };

  build();

  window.__batchExport = {
    version: VERSION,
    show: () => { panel.style.display = ''; },
    stop: () => { stopFlag = true; },
  };

  console.log('%c批量导出已就绪', 'color:#1a73e8;font-weight:600',
    `· ${findCards().length} 张课件卡片`);
})();
