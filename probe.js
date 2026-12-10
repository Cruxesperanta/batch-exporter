(async () => {
  const L = ['查看文件', '收起'];
  const EXT = /\.(pdf|ppt|pptx|doc|docx|xls|xlsx|txt|md|mp4|webm|m4v|mov|mkv|mp3|m4a|wav|flac|zip|rar|7z)(?![a-z0-9])/i;
  const txt = e => (e.textContent || '').trim();
  const chain = (e, n) => {
    const out = []; let x = e;
    for (let i = 0; i < n && x; i++) {
      const c = typeof x.className === 'string' && x.className.trim()
        ? '.' + x.className.trim().replace(/\s+/g, '.') : '';
      out.push(x.tagName.toLowerCase() + c);
      x = x.parentElement;
    }
    return out.join(' < ');
  };
  const hits = [...document.querySelectorAll('body *')]
    .filter(e => L.includes(txt(e)) && ![...e.children].some(c => L.includes(txt(c))));
  console.log('① 按钮类元素 %d 个', hits.length);
  hits.slice(0, 8).forEach((e, i) => {
    const r = e.getBoundingClientRect();
    console.log('  [' + i + ']', txt(e), '|', chain(e, 3),
      '| 可见=' + (e.offsetParent !== null),
      '| rect=' + [r.x, r.y, r.width, r.height].map(Math.round).join(','),
      '| vue=' + !!e.__vue__);
    try {
      const own = Object.keys(getEventListeners(e));
      const par = e.parentElement ? Object.keys(getEventListeners(e.parentElement)) : [];
      console.log('      自身监听:', own.join(',') || '无', '| 父级监听:', par.join(',') || '无');
    } catch (err) {}
  });
  const ext = [...document.querySelectorAll('body *')]
    .filter(e => !e.children.length && EXT.test(e.textContent || ''));
  console.log('② 带扩展名叶子节点 %d 个（可见 %d）', ext.length, ext.filter(e => e.offsetParent !== null).length);
  ext.slice(0, 6).forEach((e, i) => console.log('  [' + i + ']', txt(e).slice(0, 60),
    '| 可见=' + (e.offsetParent !== null), '|', chain(e, 3)));
  const t = hits[0];
  if (!t) { console.log('没有按钮元素，停止'); return; }
  const before = txt(t);
  const opts = { bubbles: true, cancelable: true, view: window };
  ['pointerdown', 'mousedown', 'mouseup', 'click'].forEach(k => t.dispatchEvent(new MouseEvent(k, opts)));
  await new Promise(r => setTimeout(r, 2500));
  console.log('③ 模拟点击后按钮文本:', t.isConnected ? txt(t) : '(节点已移除)', '（之前:', before + '）');
  console.log('   附件叶子总数(含隐藏):', [...document.querySelectorAll('body *')]
    .filter(e => !e.children.length && EXT.test(e.textContent || '')).length);
})();
