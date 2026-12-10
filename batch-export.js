/**
 * 批量导出课件（控制台脚本）
 *
 * 用途：在课程「课件」列表页，勾选课件卡片或附件行，自动完成
 *      打开 → 展开「查看文件」→ 按类型分流 → 保存
 *
 * 分流规则
 *  · 文档（pptx/pdf/docx/xlsx…）→ 点开 → 勾选「笔记模式」→ 取 PDF.js 字节 → 按原名存 PDF
 *  · 音视频（mp4/webm/mp3…）    → 点开 → 抓真实地址 → fetch 成文件
 *                                 跨域被挡时把直链记进 window.__batchExport.mediaLinks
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
  const VERSION = 5;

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
      await sleep(gap);
    }
    return null;
  };

  // 不要用 closest('li')：课件卡片常包在 <li> 里，会点到行容器导致跳页而不是展开。
  // 优先在元素可见位置上做一次真实坐标点击，命中它最内层的子元素，模拟人手点击。
  const clickEl = el => {
    if (!el) return false;
    try { el.scrollIntoView({ block: 'center', inline: 'nearest' }); } catch (e) {}
    const r = el.getBoundingClientRect();
    if (r.width > 8 && r.height > 8) {
      for (const [fx, fy] of [[0.18, 0.35], [0.5, 0.5], [0.5, 0.15]]) {
        const hit = document.elementFromPoint(r.left + r.width * fx, r.top + r.height * fy);
        if (hit && el.contains(hit)) { hit.click(); return true; }
      }
    }
    (el.closest('button,a,label,[role="button"],[ng-click]') || el).click();
    return true;
  };

  // 文件名里 Windows 不允许的字符
  const safeName = n => String(n || 'document')
    .replace(/[\\/:*?"<>|\r\n\t]+/g, '_')
    .replace(/^\.+/, '')
    .slice(0, 150) || 'document';

  const toPdf = n => safeName((n || 'document').replace(/\.[^.]+$/, '') + '.pdf');

  const DOC_EXT = ['pdf', 'ppt', 'pptx', 'doc', 'docx', 'xls', 'xlsx', 'txt', 'md'];
  const MEDIA_EXT = ['mp4', 'webm', 'm4v', 'mov', 'mkv', 'mp3', 'm4a', 'wav', 'flac'];

  const mediaLinks = [];
  let lastMediaUrl = '';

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

  // 只处理属于预览弹窗的那一个关闭按钮
  const closePreview = async () => {
    const x = document.querySelector('.ivu-modal-close');
    if (!x || !x.offsetParent) return false;
    clickEl(x);
    await wait(() => {
      const c = document.querySelector('.ivu-modal-close');
      return !c || !c.offsetParent;
    }, 8000);
    return true;
  };

  /* ================= 附件行 ================= */

  const rowText = row => String(row.textContent || '').replace(/\s+/g, ' ').trim();

  // 优先读平台给的扩展名节点；退而求其次才用正则，且要求点在“扩展名”位置上
  const rowExt = row => {
    const el = row.querySelector('[class*="file-extension"], [class*="fileExtension"], [class*="extension"]');
    if (el) {
      const t = el.textContent.trim().replace(/^\./, '').toLowerCase();
      if (/^[a-z0-9]{1,5}$/.test(t)) return t;
    }
    const m = rowText(row).match(/\.([a-z0-9]{1,5})(?=\s|$)/i);
    return m ? m[1].toLowerCase() : '';
  };

  const rowLabel = row => safeName(rowText(row).replace(/大小\s*[:：].*$/, '').trim());

  /* ================= 卡片 ================= */

  const TOGGLE = /^(查看文件|收起)$/;

  // 「查看文件」按钮可能带 <i>/<span> 图标，所以找的是“最内层、文字恰好等于标签”的元素
  const isToggleEl = e => TOGGLE.test(e.textContent.trim()) &&
    ![...e.children].some(c => TOGGLE.test(c.textContent.trim()));

  const togglesIn = root => [...root.querySelectorAll('*')]
    .filter(e => e.offsetParent !== null && isToggleEl(e));

  const allToggles = () => [...document.querySelectorAll('*')]
    .filter(e => e.offsetParent !== null && isToggleEl(e));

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

  // Vue 会把「查看文件」重建为「收起」甚至换节点，所以运行时重找，不缓存引用
  const expand = async card => {
    if (!card.root || !card.root.isConnected) throw '卡片节点已失效，请重新勾选';
    const toggle = togglesIn(card.root)[0];
    if (!toggle) throw '没找到该卡片的「查看文件」按钮';

    const mine = () => [...card.root.querySelectorAll('.file-name-row')]
      .filter(e => e.offsetParent !== null);

    if (toggle.textContent.trim() === '收起') return mine();

    const before = new Set(document.querySelectorAll('.file-name-row'));
    note('展开附件列表');
    clickEl(toggle);
    await wait(() => mine().length ||
      [...document.querySelectorAll('.file-name-row')].some(e => !before.has(e)), 12000);

    // 容器边界万一仍偏小，用「展开前后新增的行」兜底
    const fresh = [...document.querySelectorAll('.file-name-row')]
      .filter(e => !before.has(e) && e.offsetParent !== null);
    return fresh.length ? fresh : mine();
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

    note('等待 PDF 渲染（大文件较慢）');
    const app = await wait(() => {
      const a = findViewer();
      return a && a.pdfDocument !== prevDoc ? a : null;
    }, 180000);
    if (!app) throw '3 分钟没等到 PDF.js 文档（可能走 WPS 渲染）';

    note('读取字节');
    const data = await app.pdfDocument.getData();
    const name = saveBlob(data, guessName(app));
    return name + '  ' + (data.length / 1048576).toFixed(1) + 'MB';
  };

  const exportMedia = async row => {
    await closePreview();
    note('打开播放器');
    clickEl(row);

    const el = await wait(() => [...document.querySelectorAll('video,audio')]
      .find(v => v.offsetParent !== null || v.closest('.ivu-modal')), 25000);
    if (!el) throw '没找到播放器';

    let url = el.currentSrc || el.src || '';
    if (!url || url.startsWith('blob:')) {
      // blob: 不能直接下，从资源计时里捞真实请求
      const hits = performance.getEntriesByType('resource')
        .map(e => e.name)
        .filter(n => MEDIA_EXT.includes((n.match(/\.([a-z0-9]{1,5})(?=\?|$)/i) || [, ''])[1].toLowerCase()));
      url = hits[hits.length - 1] || '';
    }
    if (!url) throw '拿不到媒体地址';
    lastMediaUrl = url;

    let name = '';
    try { name = decodeURIComponent(new URL(url).searchParams.get('name') || ''); } catch (e) {}
    if (!name) name = rowLabel(row);

    note('下载媒体（可能较大）');
    const r = await fetch(url, { credentials: 'include' });
    if (!r.ok) throw '媒体 HTTP ' + r.status;
    const buf = await r.arrayBuffer();
    if (buf.byteLength < 1024) throw '媒体内容过小，可能只是预检请求';

    const saved = saveBlob(buf, name);
    return saved + '  ' + (buf.byteLength / 1048576).toFixed(1) + 'MB';
  };

  const processRow = async row => {
    const ext = rowExt(row);
    const label = rowLabel(row);
    const kind = MEDIA_EXT.includes(ext) ? 'media' : DOC_EXT.includes(ext) ? 'doc' : 'other';

    if (kind === 'other') return '⚠ 跳过（未知类型 ' + (ext || '无扩展名') + '）：' + label;

    try {
      return '✓ ' + (kind === 'media' ? await exportMedia(row) : await exportDoc(row));
    } catch (e) {
      const msg = e.message || String(e);
      if (kind === 'media' && /Failed to fetch|CORS|NetworkError|[Hh]TTP/.test(msg)) {
        mediaLinks.push({ 文件: label, 直链: lastMediaUrl });
        return '⚠ 跨域受限，直链见 __batchExport.mediaLinks';
      }
      throw msg;
    } finally {
      await closePreview();
      await sleep(700);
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
    const rec = picked.get(key);
    if (rec) unmark(rec);
    picked.delete(key);
    render();
  };

  const clearAll = () => {
    picked.forEach(unmark);
    picked.clear();
    render();
  };

  const runOne = async rec => {
    if (rec.kind === 'row') return processRow(rec.el);

    const rows = await expand(rec.el);
    if (!rows.length) throw '展开后没有附件行';

    const out = [];
    for (const row of rows) {
      if (stopFlag) break;
      try { out.push(await processRow(row)); }
      catch (e) { out.push('✗ ' + (e.message || e)); }
    }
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

    const keys = [...picked.keys()];
    let done = 0;
    try {
      for (let i = 0; i < keys.length; i++) {
        if (stopFlag) break;
        const rec = picked.get(keys[i]);
        if (!rec) continue;

        currentRec = rec;
        beginTick(`(${i + 1}/${keys.length}) ${rec.label}`);

        try {
          rec.state = await runOne(rec);
          done++;
        } catch (e) {
          rec.state = '✗ ' + (e.message || e);
          console.warn('[批量导出] 失败：', rec.label, e);
        }

        stopTick();
        currentRec = null;
        render();
        await sleep(300);
      }
    } catch (e) {
      setStatus('异常：' + (e.message || e));
      console.error('[批量导出] 异常', e);
    } finally {
      stopTick();
      currentRec = null;
      busy = false;
      stopFlag = false;
      if (runBtn) runBtn.disabled = false;
      render();
    }

    setStatus(`结束：成功 ${done}/${keys.length}`);
    if (mediaLinks.length) console.table(mediaLinks);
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

  document.addEventListener('mouseover', e => {
    if (!picking) return;
    const hit = classifyPick(e.target);
    setHover(hit ? (hit.kind === 'row' ? hit.el : hit.el.root) : null);
  }, true);

  document.addEventListener('click', e => {
    if (!picking) return;
    if (panel.contains(e.target) || banner.contains(e.target)) return;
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
      s.style.cssText = 'max-width:170px;overflow:hidden;text-overflow:ellipsis;' +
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
      const have = new Set([...picked.values()].map(nodeOf));
      let add = 0;
      findCards().forEach(c => { if (!have.has(c.root)) { addCard(c); add++; } });
      setStatus(add ? `已加入 ${add} 张卡片` : '没有新的卡片可加入（不会重复）');
      render();
    });
    mk('点选模式', '#5f6368', () => setPick(!picking), 'pick');
    mk('清空', '#5f6368', clearAll);
    runBtn = mk('开始下载', '#34a853', runBatch);
    mk('停止', '#ea4335', () => { stopFlag = true; setStatus('正在停止…'); });

    const list = document.createElement('div');
    list.dataset.list = '';
    list.style.cssText = 'max-height:320px;overflow:auto;padding:0 10px 8px';

    const tip = document.createElement('div');
    tip.style.cssText = 'padding:6px 10px;border-top:1px solid #3c4043;color:#9aa0a6;' +
      'border-radius:0 0 8px 8px';
    tip.innerHTML = '<div data-status>就绪</div>' +
      '<div style="opacity:.75">「全选课件」= 每张卡展开并处理全部附件；' +
      '「点选模式」= 只处理点中的那一行。</div>';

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
    mediaLinks,
  };

  console.log('%c批量导出已就绪', 'color:#1a73e8;font-weight:600',
    `· ${findCards().length} 张课件卡片`);
})();
