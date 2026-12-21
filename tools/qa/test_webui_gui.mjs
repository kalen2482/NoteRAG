import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const repoRoot = path.resolve(__dirname, '..', '..');
const sidebarPath = path.join(repoRoot, 'noterag', 'NoteRAG.App', 'WebUi', 'sidebar.html');

function findEdgeExe() {
  const candidates = [
    process.env.EDGE_EXE,
    'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
    'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe'
  ].filter(Boolean);
  for (const p of candidates) {
    if (fs.existsSync(p)) return p;
  }
  throw new Error('Microsoft Edge not found for headless GUI tests.');
}

async function waitForJson(url, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const res = await fetch(url);
      if (res.ok) return await res.json();
    } catch {}
    await new Promise(r => setTimeout(r, 150));
  }
  throw new Error('Timed out waiting for CDP endpoint: ' + url);
}

class CdpClient {
  constructor(wsUrl) {
    this.ws = new WebSocket(wsUrl);
    this.nextId = 1;
    this.pending = new Map();
    this.events = [];
  }
  async connect() {
    await new Promise((resolve, reject) => {
      this.ws.addEventListener('open', resolve, { once: true });
      this.ws.addEventListener('error', reject, { once: true });
    });
    this.ws.addEventListener('message', ev => {
      const msg = JSON.parse(String(ev.data));
      if (msg.id && this.pending.has(msg.id)) {
        const { resolve, reject } = this.pending.get(msg.id);
        this.pending.delete(msg.id);
        if (msg.error) reject(new Error(msg.error.message || JSON.stringify(msg.error)));
        else resolve(msg.result);
      } else if (msg.method) {
        this.events.push(msg);
      }
    });
  }
  send(method, params = {}) {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.ws.send(JSON.stringify({ id, method, params }));
    });
  }
  async evalJs(expression) {
    const res = await this.send('Runtime.evaluate', {
      expression,
      awaitPromise: true,
      returnByValue: true
    });
    if (res.exceptionDetails) {
      throw new Error('JS exception: ' + JSON.stringify(res.exceptionDetails));
    }
    return res.result ? res.result.value : undefined;
  }
  close() {
    try { this.ws.close(); } catch {}
  }
}

const __failures = [];
let __passCount = 0;

function check(cond, label) {
  if (!cond) {
    __failures.push(label);
    console.error('FAIL: ' + label);
    return false;
  }
  __passCount++;
  console.log('PASS: ' + label);
  return true;
}

async function run() {
  const edgeExe = findEdgeExe();
  const portProbe = http.createServer();
  await new Promise(r => portProbe.listen(0, '127.0.0.1', r));
  const cdpPort = portProbe.address().port;
  portProbe.close();

  const profileDir = fs.mkdtempSync(path.join(os.tmpdir(), 'NoteRAG-GuiTest-'));
  const htmlUrl = pathToFileURL(sidebarPath).href;
  const edge = spawn(edgeExe, [
    '--headless=new',
    '--disable-gpu',
    '--no-first-run',
    '--no-default-browser-check',
    `--remote-debugging-port=${cdpPort}`,
    `--user-data-dir=${profileDir}`,
    '--window-size=420,760',
    'about:blank'
  ], { stdio: 'ignore' });

  let cdp = null;
  try {
    const targets = await waitForJson(`http://127.0.0.1:${cdpPort}/json/list`);
    const pageTarget = targets.find(t => t.type === 'page') || targets[0];
    cdp = new CdpClient(pageTarget.webSocketDebuggerUrl);
    await cdp.connect();

    await cdp.send('Page.enable');
    await cdp.send('Runtime.enable');
    await cdp.send('Emulation.setDeviceMetricsOverride', {
      width: 420, height: 760, deviceScaleFactor: 1, mobile: false
    });

    // 注入 mock window.chrome.webview 拦截全部 host 通信与前端 JS 异常
    await cdp.send('Page.addScriptToEvaluateOnNewDocument', {
      source: `
        window.__postedHostMessages = [];
        window.__jsErrors = [];
        window.addEventListener('error', e => window.__jsErrors.push(e.message));
        window.addEventListener('unhandledrejection', e => window.__jsErrors.push(String(e.reason)));
        const listeners = [];
        window.chrome = {
          webview: {
            postMessage(data) {
              const obj = typeof data === 'string' ? JSON.parse(data) : data;
              window.__postedHostMessages.push(obj);
            },
            addEventListener(type, fn) {
              if (type === 'message') listeners.push(fn);
            }
          }
        };
        window.__dispatchHostMessage = function(payload) {
          for (const fn of listeners) fn({ data: payload });
        };
      `
    });

    await cdp.send('Page.navigate', { url: htmlUrl });
    await new Promise(r => setTimeout(r, 450));

    // 1. 确认初始化发送 ready 并且 0 JS 报错
    const bootState = await cdp.evalJs(`({
      errs: window.__jsErrors,
      readyCount: window.__postedHostMessages.filter(m => m.type === 'ready').length
    })`);
    check(bootState.errs.length === 0, 'Zero JS runtime errors on initial load');
    check(bootState.readyCount === 1, 'WebUI sends ready handshake once on load');

    // 2. 注入初始宿主状态并校验 420px 窄侧边栏无重叠、无横向滚动溢出
    await cdp.evalJs(`
      window.__dispatchHostMessage({ type: 'engineAndStats', engineState: 'up', pillText: '132 篇就绪', engineBadgeText: '运行中', subMetaText: '4 个笔记本 · 132 篇', noteCount: 132, notebookCount: 4, statusLine: '离线向量引擎已就绪' });
      window.__dispatchHostMessage({ type: 'scopes', notebooks: ['工作文档', '技术与学习资料'] });
      window.__dispatchHostMessage({ type: 'currentPage', ok: true, pageId: '{PG-1}', title: 'KMS 客户端安装程序密钥', notebook: '技术与学习资料', section: 'Windows综合' });
      window.__dispatchHostMessage({ type: 'settingsData', enableLiveMarkdown: true, enableMarkdownHotkeys: true, dockToOneNote: true, reserveSpaceWhenOneNoteMaximized: false, autoStartWithOneNote: true, followOneNoteLifecycle: true, closeOneNoteOnExit: false, autoOpenOneNote: false, uiTheme: 'light', embedMode: 'bge', llmApiBase: 'https://api.deepseek.com/v1', llmApiKey: 'sk-test-1234', chatModel: 'deepseek-flash' });
    `);
    await new Promise(r => setTimeout(r, 120));

    const layout420 = await cdp.evalJs(`(() => {
      const overflow = document.documentElement.scrollWidth > window.innerWidth + 1;
      const tabs = [...document.querySelectorAll('.nav-tab')].map(el => el.getBoundingClientRect());
      let tabOverlap = tabs.length !== 4;
      for (let i = 0; i < tabs.length - 1; i++) {
        if (tabs[i].right > tabs[i + 1].left + 1) tabOverlap = true;
      }
      const brandRect = document.querySelector('.brand-area').getBoundingClientRect();
      const ctrlRect = document.querySelector('.win-actions').getBoundingClientRect();
      const row1Overlap = brandRect.right > ctrlRect.left + 1;
      const pillText = document.getElementById('enginePillText').textContent;
      const kbNoteCount = document.getElementById('kbNoteCount').textContent;
      const curTitle = document.getElementById('ctxPageTitle').textContent;
      return { overflow, tabOverlap, row1Overlap, pillText, kbNoteCount, curTitle };
    })()`);
    check(!layout420.overflow, '420px sidebar has no horizontal overflow');
    check(!layout420.tabOverlap && !layout420.row1Overlap, '420px two-row topbar has zero element overlap');
    check(layout420.pillText.includes('132') && layout420.kbNoteCount.includes('132'), 'Status pill and KB card show indexed note count');
    check(layout420.curTitle.includes('KMS 客户端安装程序密钥'), 'Current OneNote page bar displays active page title');

    // 3. 测试当前页快捷 AI 动作按钮 & 流式 Markdown + <kb> 胶囊渲染 + 复制/插回清洗
    await cdp.evalJs(`
      document.querySelector('.chip-btn').click();
      window.__dispatchHostMessage({
        type: 'chatState',
        activeSessionId: 's1',
        streaming: false,
        messages: [
          { role: 'user', content: '✨ 总结核心要点：《KMS 客户端安装程序密钥》' },
          {
            role: 'ai',
            content: '### 核心结论\\n\\n| 版本 | 密钥 |\\n| --- | --- |\\n| Win2012 | XC9B7 <kb doc="Windows综合 (于 2026-8-31).md" chunk_id="c1" kb_id="k1" /> |\\n\\n\`\`\`bash\\nslmgr /ato\\n\`\`\`',
            sources: [{ label: 'Windows综合', pageId: '{PG-1}', notebook: '技术与学习资料', section: 'Windows综合' }]
          }
        ],
        sessions: [{ id: 's1', title: '总结 KMS', messageCount: 2, updatedText: '刚刚' }]
      });
    `);
    await new Promise(r => setTimeout(r, 120));

    const chatCheck = await cdp.evalJs(`(() => {
      const pageActions = window.__postedHostMessages.filter(m => m.type === 'pageAction');
      const chatEl = document.getElementById('messagesContainer') || document.getElementById('drawer-chat');
      const chatHtml = chatEl.innerHTML;
      const chatText = chatEl.textContent;
      const citeBtn = document.querySelector('.inline-kb-pill');
      if (citeBtn) citeBtn.click();
      const copyBtn = [...document.querySelectorAll('.act-btn')].find(b => b.textContent.includes('复制'));
      const insertBtn = [...document.querySelectorAll('.act-btn')].find(b => b.textContent.includes('插入到笔记'));
      if (copyBtn) copyBtn.click();
      if (insertBtn) insertBtn.click();
      const openDoc = window.__postedHostMessages.find(m => m.type === 'openDocByName');
      const copyMsg = window.__postedHostMessages.find(m => m.type === 'copyText');
      const insMsg = window.__postedHostMessages.find(m => m.type === 'insertToOneNote');
      return {
        pageActionKind: pageActions.length > 0 ? pageActions[0].kind : '',
        hasTable: chatHtml.includes('<table'),
        hasPre: chatHtml.includes('<pre'),
        hasRawKbTagInText: chatText.includes('<kb'),
        hasCleanPill: !!citeBtn && citeBtn.textContent.includes('Windows综合'),
        openDocName: openDoc ? openDoc.docName : '',
        copyClean: copyMsg ? !copyMsg.text.includes('<kb') : false,
        insertClean: insMsg ? !insMsg.markdown.includes('<kb') : false
      };
    })()`);
    check(chatCheck.pageActionKind === 'summary', 'Clicking 总结本页 posts pageAction(summary)');
    check(chatCheck.hasTable && chatCheck.hasPre, 'Markdown GFM table and fenced code block render visually');
    check(!chatCheck.hasRawKbTagInText && chatCheck.hasCleanPill, 'Raw <kb> tags are replaced with clean clickable citation pills');
    check(chatCheck.openDocName === 'Windows综合 (于 2026-8-31).md', 'Clicking citation pill triggers OneNote navigation with exact docName');
    check(chatCheck.copyClean && chatCheck.insertClean, 'Copy and Insert-to-OneNote strip internal <kb> tags cleanly');

    // 4. 全 Tab 切换校验（历史 -> 知识库 -> 设置）
    for (const t of ['history', 'kb', 'settings']) {
      await cdp.evalJs(`switchTab('${t}');`);
      await new Promise(r => setTimeout(r, 60));
      const vis = await cdp.evalJs(`({
        drawerActive: document.getElementById('drawer-${t}').classList.contains('active'),
        chatActive: document.getElementById('drawer-chat').classList.contains('active')
      })`);
      check(vis.drawerActive && !vis.chatActive, `Tab '${t}' activates its drawer and hides chat drawer`);
    }

    // 5. 深浅主题切换真实 CSS 计算样式校验
    await cdp.evalJs(`document.getElementById('setUiTheme').value = 'dark'; applyTheme('dark');`);
    const darkBg = await cdp.evalJs(`getComputedStyle(document.body).backgroundColor`);
    await cdp.evalJs(`document.getElementById('setUiTheme').value = 'light'; applyTheme('light');`);
    const lightBg = await cdp.evalJs(`getComputedStyle(document.body).backgroundColor`);
    check(darkBg !== lightBg && darkBg.startsWith('rgb('), `Theme switcher changes real body background (dark=${darkBg}, light=${lightBg})`);

    // 6. 设置页全部开关（含自动分屏预留开关）、一键贴靠、一键诊断/修复、诊断包、许可入口 & 保存设置完整字段校验
    const settingsOps = await cdp.evalJs(`(() => {
      const reserveBefore = document.getElementById('setReserveSpaceMax').checked;
      document.getElementById('setReserveSpaceMax').checked = true;
      document.getElementById('setDockToOneNote').checked = false;
      document.getElementById('setExitSyncMode').value = 'independent';
      document.getElementById('setUiTheme').value = 'dark';
      saveSettings();
      const saved = window.__postedHostMessages.filter(m => m.type === 'saveSettings').pop();
      const btns = [...document.querySelectorAll('#drawer-settings button')];
      for (const label of ['立即贴靠到 OneNote', '一键诊断', '一键修复加载项', '导出脱敏诊断包', '隐私与开源许可']) {
        const b = btns.find(x => x.textContent.includes(label));
        if (b) b.click();
      }
      const types = new Set(window.__postedHostMessages.map(m => m.type));
      return { reserveBefore, saved, types: [...types] };
    })()`);
    check(settingsOps.reserveBefore === false &&
      settingsOps.saved &&
      settingsOps.saved.dockToOneNote === false &&
      settingsOps.saved.reserveSpaceWhenOneNoteMaximized === true &&
      settingsOps.saved.followOneNoteLifecycle === false &&
      settingsOps.saved.uiTheme === 'dark',
      'saveSettings persists dockToOneNote, reserveSpaceWhenOneNoteMaximized, followOneNoteLifecycle, and uiTheme accurately');
    for (const needed of ['dockNow', 'runOneClickDiagnostics', 'repairAddinHealth', 'exportDiagnostics', 'openLicenses']) {
      check(settingsOps.types.includes(needed), `Settings button dispatches '${needed}' host command`);
    }

    // 7. v1.0.5-v1.0.6 更新说明 Markdown 渲染、XSS 防护与隐藏清理校验
    const updateCheck = await cdp.evalJs(`(() => {
      window.__dispatchHostMessage({
        type: 'updateState',
        status: 'available',
        message: '发现新版本 v1.0.6（当前 v1.0.5）',
        notes: '### 更新亮点\\n- **自动分屏**：[说明](https://github.com/kalen2482/NoteRAG-Releases) [恶意](javascript:alert(1)) <script>window.__xss=1</script>',
        canDownload: true,
        releaseUrl: 'https://github.com/kalen2482/NoteRAG-Releases/releases/tag/v1.0.6',
        assetName: 'NoteRAG-Update-1.0.6-FreeBeta.exe',
        progress: 0,
        showProgress: false
      });
      const boxVisible = document.getElementById('updateNotesBox').style.display === 'block';
      const boxHtml = document.getElementById('updateNotesBox').innerHTML;
      const dlVisible = document.getElementById('btnDownloadUpdate').style.display !== 'none';
      window.__dispatchHostMessage({ type: 'updateState', status: 'latest', message: '当前已是最新版本', canDownload: false, releaseUrl: '', assetName: '', progress: 0, showProgress: false });
      const hiddenAfterLatest = document.getElementById('updateNotesBox').style.display === 'none' && document.getElementById('updateNotesBox').innerHTML === '';
      return { boxVisible, boxHtml, dlVisible, xssRan: !!window.__xss, hiddenAfterLatest };
    })()`);
    check(updateCheck.boxVisible &&
      updateCheck.dlVisible &&
      updateCheck.boxHtml.includes('<h3') &&
      updateCheck.boxHtml.includes('<ul') &&
      !updateCheck.boxHtml.includes('href="javascript:') &&
      !updateCheck.xssRan &&
      updateCheck.hiddenAfterLatest,
      'Update notes render formatted Markdown safely without XSS and clear on latest state');

    // 8. 检索范围防滚轮、高亮引导语、resetScope 及 SSE 错误卡片/流式停止按钮态校验
    const scopeAndSseCheck = await cdp.evalJs(`(() => {
      switchTab('chat');
      const sel = document.getElementById('scopeSelect');
      const inp = document.getElementById('chatInput');
      sel.value = '__current_page__';
      sel.dispatchEvent(new Event('change'));
      const filteredClass = sel.classList.contains('scope-filtered');
      const pagePlaceholder = inp.placeholder;
      sel.dispatchEvent(new WheelEvent('wheel', { deltaY: 120, cancelable: true }));
      const keptAfterWheel = sel.value === '__current_page__';
      window.__dispatchHostMessage({ type: 'resetScope' });
      const resetOk = sel.value === '' && !sel.classList.contains('scope-filtered');

      window.__dispatchHostMessage({
        type: 'chatState',
        activeSessionId: 's_err',
        streaming: true,
        thinkingStage: '正在生成…',
        messages: [
          { role: 'user', content: '测试问题' },
          { role: 'ai', content: '', isError: false }
        ],
        sessions: []
      });
      const stopLabel = document.getElementById('btnSendLabel').textContent;

      window.__dispatchHostMessage({
        type: 'chatState',
        activeSessionId: 's_err',
        streaming: false,
        messages: [
          { role: 'user', content: '测试问题' },
          { role: 'ai', content: '⚠️ 模型调用失败：timeout', isError: true, sources: [] }
        ],
        sessions: []
      });
      const sendLabel = document.getElementById('btnSendLabel').textContent;
      const errCard = document.querySelector('.ai-card.error');
      const copyInErr = errCard ? errCard.querySelector('.act-btn') : null;
      const insertInErr = errCard ? errCard.querySelector('.act-btn.insert') : null;
      return { filteredClass, pagePlaceholder, keptAfterWheel, resetOk, stopLabel, sendLabel, hasErrCard: !!errCard, hasCopyInErr: !!copyInErr, hasInsertInErr: !!insertInErr };
    })()`);
    check(scopeAndSseCheck.filteredClass &&
      scopeAndSseCheck.pagePlaceholder.includes('当前页') &&
      scopeAndSseCheck.keptAfterWheel &&
      scopeAndSseCheck.resetOk,
      'scopeSelect highlights active filter, blocks wheel changes, and resets via resetScope');
    check(scopeAndSseCheck.stopLabel.includes('停止') &&
      scopeAndSseCheck.sendLabel.includes('发送') &&
      scopeAndSseCheck.hasErrCard &&
      scopeAndSseCheck.hasCopyInErr &&
      !scopeAndSseCheck.hasInsertInErr,
      'Streaming button label toggles and SSE error card hides insert button while keeping copy');

    // 9. 切换到 900x640 宽窗口视口再次校验零横向溢出与零 JS 错误
    await cdp.send('Emulation.setDeviceMetricsOverride', {
      width: 900, height: 640, deviceScaleFactor: 1, mobile: false
    });
    await new Promise(r => setTimeout(r, 80));
    const wideCheck = await cdp.evalJs(`({
      overflow: document.documentElement.scrollWidth > window.innerWidth + 1,
      errs: window.__jsErrors
    })`);
    check(!wideCheck.overflow && wideCheck.errs.length === 0, '900x640 wide viewport has zero overflow and zero JS errors');

    if (__failures.length > 0) {
      throw new Error('GUI assertions failed (' + __failures.length + '): ' + __failures.join('; '));
    }
    console.log('GUI_TESTS_ALL_PASSED=' + __passCount);
  } finally {
    if (cdp) cdp.close();
    try { edge.kill(); } catch {}
    await new Promise(r => setTimeout(r, 250));
    try { fs.rmSync(profileDir, { recursive: true, force: true }); } catch {}
  }
}

run().catch(err => {
  console.error(err);
  process.exit(1);
});
