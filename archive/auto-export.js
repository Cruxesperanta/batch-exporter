// 一键导出课件：自动点附件 → 勾选笔记模式 → 等 PDF.js → 按原名保存
// 用法：进入某个课件的活动页（能看到附件表那一屏），整段粘到控制台，点右上角按钮。
//       多附件课件用 window.__grab(1)、__grab(2) 指定第几个（从 0 数）。

(() => {
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const toPdf = n => (n || 'document').replace(/\.[^.]+$/, '') + '.pdf';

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

  // iView 复选框的文字是 label 上的裸文本节点，不能要求「无子元素」
  const byText = (txt, sel = 'label,button,a,span,div,li') =>
    [...document.querySelectorAll(sel)].find(e =>
      e.offsetParent !== null &&
      e.textContent.trim() === txt &&
      [...e.childNodes].some(n => n.nodeType === 3 && n.textContent.trim() === txt));

  const clickEl = el => {
    if (!el) return false;
    (el.closest('label,button,a,li,[role="button"],[ng-click]') || el).click();
    return true;
  };

  const wait = async (probe, timeout = 40000, gap = 700) => {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      const v = probe();
      if (v) return v;
      await sleep(gap);
    }
    return null;
  };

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
    return toPdf(app.pdfDocument.filename || document.title || 'document');
  };

  const closeModal = async () => {
    const x = byText('×', '.ivu-modal-close, .ivu-modal-header-inner *, button, span')
      || document.querySelector('.ivu-modal-close');
    if (!x) return false;
    clickEl(x);
    await wait(() => !document.querySelector('.ivu-modal-body iframe'), 6000);
    return true;
  };

  const say = (b, t) => { b.textContent = t; console.log(t); };

  const grab = async (b, idx = 0, fresh = false) => {
    try {
      if (fresh) await closeModal();

      // ① 预览弹窗没开就点附件行
      if (!findViewer() && !document.querySelector('.ivu-modal-body iframe')) {
        const rows = [...document.querySelectorAll('.file-name-row')]
          .filter(e => e.offsetParent !== null);
        if (!rows.length) return say(b, '当前页没有附件行，先进入课件活动页');
        if (!rows[idx]) return say(b, `本页只有 ${rows.length} 个附件，没有第 ${idx + 1} 个`);
        say(b, '① 打开：' + rows[idx].textContent.trim().replace(/\s+/g, ' ').slice(0, 28));
        clickEl(rows[idx]);
      }

      // ② 勾选笔记模式（弹窗标题栏的 iView 复选框）
      const toggle = await wait(() => byText('笔记模式'), 20000);
      if (toggle) {
        const checked = toggle.querySelector('.ivu-checkbox-checked') ||
          toggle.classList.contains('ivu-checkbox-checked');
        if (!checked) { say(b, '② 勾选笔记模式…'); clickEl(toggle); }
        else say(b, '② 笔记模式已开');
      } else say(b, '② 没找到笔记模式，直接探测 PDF.js…');

      // ③ 等 PDF.js 就绪（大文件转码可能很慢）
      const app = await wait(findViewer, 90000);
      if (!app) return say(b, '超时：没等到 PDF.js，该文件可能走 WPS 渲染');

      // ④ 取字节并保存
      say(b, '③ 读取字节…');
      const bytes = await app.pdfDocument.getData();
      const name = guessName(app);

      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
      a.download = name;
      a.click();

      const n = (bytes.length / 1048576).toFixed(1);
      window.__lastPdf = { bytes, name };
      say(b, '✓ ' + name + '  ' + n + ' MB');
      setTimeout(() => say(b, '导出课件（__grab(n) 取下一个）'), 8000);
    } catch (e) {
      say(b, '失败: ' + e.message);
    }
  };

  const old = document.getElementById('pdfjs-auto-btn');
  if (old) old.remove();

  const b = document.createElement('button');
  b.id = 'pdfjs-auto-btn';
  b.textContent = '导出课件';
  b.style.cssText = 'position:fixed;top:70px;right:14px;z-index:2147483647;' +
    'padding:10px 16px;font:600 13px/1.4 system-ui;cursor:pointer;border:0;' +
    'border-radius:6px;background:#1a73e8;color:#fff;max-width:400px;text-align:left;' +
    'box-shadow:0 2px 10px rgba(0,0,0,.3)';
  b.onclick = () => grab(b);
  document.body.appendChild(b);

  window.__grab = idx => grab(b, Number(idx) || 0, true);
})();
