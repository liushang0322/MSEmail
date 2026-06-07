#!/usr/bin/env python3
"""Local web UI for the Hotmail/Outlook verification-code monitor."""

import argparse
import json
import re
import threading
import time
import uuid
import webbrowser
from concurrent.futures import ThreadPoolExecutor, as_completed
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from types import SimpleNamespace
from urllib.parse import urlparse

import ms_code_monitor as core


DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765
CONFIG_SAVE_LOCK = threading.Lock()
SESSIONS = {}
SESSIONS_LOCK = threading.Lock()


INDEX_HTML = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Hotmail / Outlook 验证码监控</title>
  <style>
    :root {
      color-scheme: dark;
      --bg: #081018;
      --panel: rgba(14, 24, 35, 0.86);
      --panel-strong: rgba(20, 33, 48, 0.96);
      --line: rgba(141, 164, 190, 0.22);
      --text: #edf7ff;
      --muted: #94a8bd;
      --accent: #64f4d2;
      --accent-2: #8fa7ff;
      --danger: #ff7777;
      --warn: #ffd36a;
      --ok: #7cffb5;
      --shadow: 0 24px 80px rgba(0, 0, 0, 0.36);
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }

    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      color: var(--text);
      background:
        radial-gradient(circle at 12% 8%, rgba(100, 244, 210, 0.18), transparent 28rem),
        radial-gradient(circle at 88% 12%, rgba(143, 167, 255, 0.16), transparent 30rem),
        linear-gradient(145deg, #071018 0%, #0a121d 44%, #071018 100%);
    }

    body::before {
      content: "";
      position: fixed;
      inset: 0;
      pointer-events: none;
      background-image:
        linear-gradient(rgba(255,255,255,0.035) 1px, transparent 1px),
        linear-gradient(90deg, rgba(255,255,255,0.035) 1px, transparent 1px);
      background-size: 42px 42px;
      mask-image: linear-gradient(to bottom, rgba(0,0,0,0.8), transparent 72%);
    }

    main {
      width: min(1220px, calc(100% - 32px));
      margin: 0 auto;
      padding: 34px 0 56px;
      position: relative;
      z-index: 1;
    }

    header {
      display: grid;
      grid-template-columns: 1.4fr 0.8fr;
      gap: 18px;
      align-items: stretch;
      margin-bottom: 18px;
    }

    .hero, .card {
      border: 1px solid var(--line);
      background: var(--panel);
      backdrop-filter: blur(18px);
      border-radius: 26px;
      box-shadow: var(--shadow);
    }

    .hero { padding: 28px; }
    .eyebrow {
      display: inline-flex;
      gap: 8px;
      align-items: center;
      color: var(--accent);
      border: 1px solid rgba(100, 244, 210, 0.32);
      background: rgba(100, 244, 210, 0.07);
      padding: 7px 11px;
      border-radius: 999px;
      font-size: 12px;
      letter-spacing: 0.08em;
      text-transform: uppercase;
    }

    h1 {
      margin: 18px 0 10px;
      font-size: clamp(32px, 5vw, 58px);
      line-height: 0.95;
      letter-spacing: -0.05em;
    }

    p { color: var(--muted); line-height: 1.7; margin: 0; }

    .hero-actions { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 22px; }
    button {
      border: 0;
      border-radius: 15px;
      padding: 12px 16px;
      color: #071018;
      background: var(--accent);
      font-weight: 760;
      cursor: pointer;
      transition: transform .15s ease, opacity .15s ease, background .15s ease;
    }
    button:hover { transform: translateY(-1px); }
    button:disabled { opacity: 0.45; cursor: not-allowed; transform: none; }
    button.secondary { background: rgba(255,255,255,0.08); color: var(--text); border: 1px solid var(--line); }
    button.danger { background: rgba(255, 119, 119, 0.14); color: #ffd0d0; border: 1px solid rgba(255, 119, 119, 0.32); }

    .status-card { padding: 22px; display: grid; gap: 14px; }
    .metric-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px; }
    .metric {
      border: 1px solid var(--line);
      border-radius: 18px;
      padding: 14px;
      background: rgba(255,255,255,0.045);
    }
    .metric b { display: block; font-size: 24px; margin-bottom: 4px; }
    .metric span { color: var(--muted); font-size: 12px; }

    .layout { display: grid; grid-template-columns: 420px 1fr; gap: 18px; align-items: start; }
    .card { padding: 20px; }
    .card h2 { margin: 0 0 14px; font-size: 18px; letter-spacing: -0.02em; }

    label { display: block; color: var(--muted); font-size: 13px; margin: 15px 0 8px; }
    textarea, input, select {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 16px;
      background: rgba(3, 9, 15, 0.72);
      color: var(--text);
      padding: 12px 13px;
      outline: none;
      font: inherit;
    }
    textarea { min-height: 132px; resize: vertical; }
    textarea:focus, input:focus, select:focus { border-color: rgba(100, 244, 210, 0.68); box-shadow: 0 0 0 4px rgba(100, 244, 210, 0.08); }
    .row { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
    .checks { display: grid; gap: 10px; margin-top: 14px; }
    .check { display: flex; align-items: center; gap: 8px; color: var(--muted); font-size: 13px; }
    .check input { width: auto; }

    details {
      border: 1px solid var(--line);
      border-radius: 18px;
      padding: 12px 14px 14px;
      background: rgba(255,255,255,0.035);
      margin-top: 14px;
    }
    summary { cursor: pointer; color: var(--text); font-weight: 700; }

    .account-list, .log-list, .code-list { display: grid; gap: 10px; }
    .account-item, .log-item, .code-item {
      border: 1px solid var(--line);
      background: rgba(255,255,255,0.045);
      border-radius: 18px;
      padding: 13px 14px;
    }
    .account-item { display: flex; justify-content: space-between; gap: 12px; align-items: center; }
    .pill {
      display: inline-flex;
      align-items: center;
      border-radius: 999px;
      padding: 5px 8px;
      font-size: 12px;
      border: 1px solid var(--line);
      color: var(--muted);
      white-space: nowrap;
    }
    .pill.ok { color: var(--ok); border-color: rgba(124,255,181,0.35); background: rgba(124,255,181,0.08); }
    .pill.warn { color: var(--warn); border-color: rgba(255,211,106,0.35); background: rgba(255,211,106,0.08); }
    .pill.danger { color: var(--danger); border-color: rgba(255,119,119,0.35); background: rgba(255,119,119,0.08); }

    .code-item {
      position: relative;
      overflow: hidden;
      border-color: rgba(100,244,210,0.34);
      background: linear-gradient(135deg, rgba(100,244,210,0.12), rgba(143,167,255,0.08));
    }
    .code-line { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    .code {
      font-size: clamp(30px, 6vw, 52px);
      line-height: 1;
      letter-spacing: 0.08em;
      font-weight: 900;
      color: var(--accent);
      text-shadow: 0 0 24px rgba(100,244,210,0.24);
    }
    .meta { color: var(--muted); font-size: 13px; line-height: 1.55; margin-top: 8px; }
    .empty {
      border: 1px dashed rgba(141,164,190,0.34);
      border-radius: 20px;
      padding: 24px;
      text-align: center;
      color: var(--muted);
      background: rgba(255,255,255,0.025);
    }
    .columns { display: grid; grid-template-columns: 1fr; gap: 18px; }
    .topbar { display: flex; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 14px; }
    .small { color: var(--muted); font-size: 12px; }
    .toast {
      position: fixed;
      right: 18px;
      bottom: 18px;
      width: min(420px, calc(100% - 36px));
      border: 1px solid var(--line);
      background: var(--panel-strong);
      border-radius: 18px;
      padding: 14px 16px;
      box-shadow: var(--shadow);
      display: none;
      z-index: 5;
    }
    .toast.show { display: block; }
    .toast.error { border-color: rgba(255,119,119,0.42); }

    @media (max-width: 920px) {
      header, .layout { grid-template-columns: 1fr; }
      .hero { padding: 22px; }
    }
    @media (max-width: 560px) {
      main { width: min(100% - 20px, 1220px); padding-top: 16px; }
      .row, .metric-grid { grid-template-columns: 1fr; }
      .hero-actions { display: grid; }
      button { width: 100%; }
    }
  </style>
</head>
<body>
  <main>
    <header>
      <section class="hero">
        <div class="eyebrow">Local Mail Watcher</div>
        <h1>Hotmail / Outlook 验证码监控</h1>
        <p>每行粘贴一个账号：<code>邮箱----密码----clientId----refreshToken</code>。后台只在本机内存里使用这些信息读取收件箱和垃圾箱，发现验证码后实时显示。</p>
        <div class="hero-actions">
          <button id="startBtn">开始监控</button>
          <button id="onceBtn" class="secondary">检查一次</button>
          <button id="stopBtn" class="danger" disabled>停止</button>
          <button id="clearBtn" class="secondary">清空结果</button>
        </div>
      </section>

      <aside class="status-card card">
        <div class="metric-grid">
          <div class="metric"><b id="accountCount">0</b><span>输入账号</span></div>
          <div class="metric"><b id="targetCount">0</b><span>监控邮箱</span></div>
          <div class="metric"><b id="codeCount">0</b><span>已发现验证码</span></div>
          <div class="metric"><b id="pollState">Idle</b><span>当前状态</span></div>
        </div>
        <p id="statusText" class="small">请按四段格式粘贴账号，每行一个。</p>
      </aside>
    </header>

    <section class="layout">
      <aside class="card">
        <h2>监控设置</h2>
        <label for="accountLines">账号行，每行一个，格式固定</label>
        <textarea id="accountLines" placeholder="user@hotmail.com----password----clientId----refreshToken"></textarea>

        <div class="row">
          <div>
            <label for="interval">轮询间隔，秒</label>
            <input id="interval" type="number" min="1" step="1" value="5">
          </div>
          <div>
            <label for="timeout">超时，秒</label>
            <input id="timeout" type="number" min="0" step="1" value="300">
          </div>
        </div>

        <div class="row">
          <div>
            <label for="mailboxes">邮箱文件夹</label>
            <input id="mailboxes" value="INBOX,Junk">
          </div>
          <div>
            <label for="top">每个文件夹读取封数</label>
            <input id="top" type="number" min="1" max="50" value="10">
          </div>
        </div>

        <div class="row">
          <div>
            <label for="transport">读取方式</label>
            <select id="transport">
              <option value="auto">自动</option>
              <option value="graph">Microsoft Graph</option>
              <option value="outlook">Outlook REST</option>
              <option value="imap">IMAP XOAUTH2</option>
            </select>
          </div>
          <div>
            <label for="codeLengths">验证码位数</label>
            <input id="codeLengths" value="6">
          </div>
        </div>

        <details>
          <summary>高级过滤</summary>
          <label for="sender">发件人包含，多个用换行或逗号</label>
          <textarea id="sender" placeholder="account&#10;security" style="min-height:72px"></textarea>
          <label for="subject">主题包含，多个用换行或逗号</label>
          <textarea id="subject" placeholder="OpenAI&#10;verification" style="min-height:72px"></textarea>
          <label for="keyword">正文关键词，多个用换行或逗号</label>
          <textarea id="keyword" placeholder="verification code" style="min-height:72px"></textarea>
          <label for="pattern">自定义验证码正则，第一捕获组优先</label>
          <textarea id="pattern" placeholder="code[^0-9]{0,20}(\d{6})" style="min-height:72px"></textarea>
          <label for="output">结果文件</label>
          <input id="output" value="codes.jsonl">
          <div class="checks">
            <label class="check"><input id="includeExisting" type="checkbox"> 扫描已有最近邮件</label>
            <label class="check"><input id="strictRecipient" type="checkbox"> 必须匹配收件人</label>
            <label class="check"><input id="exitAfterAll" type="checkbox"> 每个邮箱找到一次后停止</label>
            <label class="check"><input id="noSaveRefreshToken" type="checkbox" checked> 不把轮换后的 refresh token 写入文件</label>
          </div>
        </details>
      </aside>

      <section class="columns">
        <div class="card">
          <div class="topbar">
            <h2>发现的验证码</h2>
            <span id="lastPoll" class="small">尚未轮询</span>
          </div>
          <div id="codes" class="code-list"><div class="empty">开始监控后，新验证码会显示在这里。</div></div>
        </div>

        <div class="card">
          <div class="topbar">
            <h2>账号行预览</h2>
            <button id="reloadAccounts" class="secondary">预览输入</button>
          </div>
          <div id="accounts" class="account-list"><div class="empty">请先粘贴账号行。</div></div>
        </div>

        <div class="card">
          <div class="topbar">
            <h2>运行日志</h2>
            <span class="small">仅显示本次页面会话</span>
          </div>
          <div id="logs" class="log-list"></div>
        </div>
      </section>
    </section>
  </main>

  <div id="toast" class="toast"></div>

  <script>
    const $ = (id) => document.getElementById(id);
    const state = {
      sessionId: null,
      timer: null,
      polling: false,
      codes: [],
      deadlineAt: 0,
    };

    function parseList(value) {
      return String(value || '').split(/[\n,;]+/).map((item) => item.trim()).filter(Boolean);
    }

    function parseAccountLines(value) {
      const accounts = [];
      const errors = [];
      String(value || '').split(/\r?\n/).forEach((line, index) => {
        const raw = line.trim();
        if (!raw || raw.startsWith('#')) return;
        const parts = raw.split('----');
        if (parts.length < 4) {
          errors.push(`第 ${index + 1} 行不是四段格式`);
          return;
        }
        const email = parts.shift().trim();
        const password = parts.shift().trim();
        const clientId = parts.shift().trim();
        const refreshToken = parts.join('----').trim();
        if (!email || !email.includes('@')) errors.push(`第 ${index + 1} 行邮箱无效`);
        if (!clientId || !refreshToken) errors.push(`第 ${index + 1} 行缺少 clientId 或 refreshToken`);
        accounts.push({ email, password, clientId, refreshToken });
      });
      return { accounts, errors };
    }

    function toast(message, error = false) {
      const el = $('toast');
      el.textContent = message;
      el.className = 'toast show' + (error ? ' error' : '');
      clearTimeout(el._timer);
      el._timer = setTimeout(() => el.className = 'toast', 3600);
    }

    function logLine(message, type = 'info') {
      const el = document.createElement('div');
      el.className = 'log-item';
      const color = type === 'error' ? 'danger' : type === 'ok' ? 'ok' : type === 'warn' ? 'warn' : '';
      el.innerHTML = `<span class="pill ${color}">${new Date().toLocaleTimeString()}</span> ${escapeHtml(message)}`;
      $('logs').prepend(el);
    }

    function escapeHtml(value) {
      return String(value ?? '').replace(/[&<>"]/g, (ch) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[ch]));
    }

    async function api(path, options = {}) {
      const response = await fetch(path, {
        ...options,
        headers: {
          'Content-Type': 'application/json',
          Accept: 'application/json',
          ...(options.headers || {}),
        },
      });
      const text = await response.text();
      let payload = {};
      try { payload = text ? JSON.parse(text) : {}; } catch { payload = { raw: text }; }
      if (!response.ok || payload.ok === false) {
        throw new Error(payload.error || payload.message || text || `HTTP ${response.status}`);
      }
      return payload;
    }

    function collectPayload() {
      return {
        accountLines: $('accountLines').value,
        interval: Number($('interval').value) || 5,
        timeout: Number($('timeout').value) || 0,
        mailboxes: $('mailboxes').value,
        top: Number($('top').value) || 10,
        transport: $('transport').value,
        codeLengths: $('codeLengths').value,
        sender: parseList($('sender').value),
        subject: parseList($('subject').value),
        keyword: parseList($('keyword').value),
        pattern: parseList($('pattern').value),
        output: $('output').value || 'codes.jsonl',
        includeExisting: $('includeExisting').checked,
        strictRecipient: $('strictRecipient').checked,
        exitAfterAll: $('exitAfterAll').checked,
        noSaveRefreshToken: $('noSaveRefreshToken').checked,
      };
    }

    async function loadAccounts() {
      const parsed = parseAccountLines($('accountLines').value);
      $('accountCount').textContent = parsed.accounts.length;
      renderAccounts(parsed.accounts.map((account) => ({
        email: account.email,
        aliases: [],
        hasClientId: Boolean(account.clientId),
        hasRefreshToken: Boolean(account.refreshToken),
        enabled: true,
      })), parsed.errors);
      $('statusText').textContent = parsed.errors.length
        ? `输入有 ${parsed.errors.length} 个格式问题`
        : parsed.accounts.length
          ? `已解析 ${parsed.accounts.length} 个账号，密码/token 不会显示在页面预览中。`
          : '请按四段格式粘贴账号，每行一个。';
    }

    function renderAccounts(accounts, errors = []) {
      if (errors.length) {
        $('accounts').innerHTML = errors.map((error) => `<div class="account-item"><div>${escapeHtml(error)}</div><span class="pill danger">invalid</span></div>`).join('');
        return;
      }
      if (!accounts.length) {
        $('accounts').innerHTML = '<div class="empty">请先粘贴账号行。</div>';
        return;
      }
      $('accounts').innerHTML = accounts.map((account) => {
        const ok = account.hasClientId && account.hasRefreshToken;
        const aliasText = account.aliases && account.aliases.length ? `<div class="small">别名：${account.aliases.map(escapeHtml).join(', ')}</div>` : '';
        return `<div class="account-item">
          <div><strong>${escapeHtml(account.email)}</strong>${aliasText}</div>
          <span class="pill ${ok ? 'ok' : 'warn'}">${ok ? 'ready' : 'missing token'}</span>
        </div>`;
      }).join('');
    }

    function setRunning(running) {
      $('startBtn').disabled = running;
      $('onceBtn').disabled = running;
      $('stopBtn').disabled = !running;
      $('pollState').textContent = running ? 'Run' : 'Idle';
    }

    async function startMonitor(runOnce = false) {
      stopTimer(false);
      const payload = collectPayload();
      const parsed = parseAccountLines(payload.accountLines);
      if (parsed.errors.length || !parsed.accounts.length) {
        loadAccounts();
        toast(parsed.errors[0] || '请先粘贴账号行。', true);
        return;
      }
      try {
        const session = await api('/api/sessions', { method: 'POST', body: JSON.stringify(payload) });
        state.sessionId = session.sessionId;
        state.deadlineAt = session.deadlineAt || 0;
        $('targetCount').textContent = session.targets.length;
        setRunning(!runOnce);
        logLine(`会话已创建，监控 ${session.targets.length} 个邮箱。`, 'ok');
        await pollNow();
        if (!runOnce) {
          const ms = Math.max(1000, Number(payload.interval || 5) * 1000);
          state.timer = setInterval(pollNow, ms);
        } else {
          await stopSession(false);
        }
      } catch (error) {
        toast(error.message, true);
        logLine(error.message, 'error');
        setRunning(false);
      }
    }

    async function pollNow() {
      if (!state.sessionId || state.polling) return;
      state.polling = true;
      $('pollState').textContent = 'Poll';
      try {
        const payload = await api(`/api/sessions/${state.sessionId}/poll`, { method: 'POST', body: '{}' });
        $('lastPoll').textContent = `上次轮询：${new Date().toLocaleTimeString()}`;
        if (payload.busy) {
          logLine('上一轮还未结束，跳过本次轮询。', 'warn');
          return;
        }
        for (const item of payload.events || []) addCode(item);
        for (const error of payload.errors || []) logLine(`${error.targetEmail}: ${error.error}`, 'error');
        for (const check of payload.checks || []) {
          logLine(`${check.targetEmail} 已检查，${check.transport || 'unknown'}，邮件 ${check.messageCount} 封，验证码 ${check.codeCount} 个。`, check.codeCount ? 'ok' : 'info');
        }
        if (payload.completed) {
          toast('所有目标邮箱都已发现验证码。');
          await stopSession(false);
        }
        if (payload.timedOut) {
          toast('监控已超时。');
          await stopSession(false);
        }
      } catch (error) {
        toast(error.message, true);
        logLine(error.message, 'error');
      } finally {
        state.polling = false;
        $('pollState').textContent = state.timer ? 'Run' : 'Idle';
      }
    }

    function addCode(event) {
      state.codes.unshift(event);
      $('codeCount').textContent = state.codes.length;
      renderCodes();
      toast(`${event.targetEmail} 验证码：${event.code}`);
    }

    function renderCodes() {
      if (!state.codes.length) {
        $('codes').innerHTML = '<div class="empty">开始监控后，新验证码会显示在这里。</div>';
        return;
      }
      $('codes').innerHTML = state.codes.map((event) => `
        <article class="code-item">
          <div class="code-line">
            <div class="code">${escapeHtml(event.code)}</div>
            <span class="pill ok">${escapeHtml(event.targetEmail)}</span>
            <span class="pill">${escapeHtml(event.transportMailbox || 'mail')}</span>
          </div>
          <div class="meta">
            发件人：${escapeHtml(event.from || 'unknown')}<br>
            时间：${escapeHtml(event.receivedDateTime || 'unknown')}<br>
            主题：${escapeHtml(event.subject || '')}
          </div>
        </article>`).join('');
    }

    function stopTimer(updateButtons = true) {
      if (state.timer) clearInterval(state.timer);
      state.timer = null;
      if (updateButtons) setRunning(false);
    }

    async function stopSession(showLog = true) {
      stopTimer(true);
      const id = state.sessionId;
      state.sessionId = null;
      if (id) {
        try { await api(`/api/sessions/${id}`, { method: 'DELETE' }); } catch {}
      }
      if (showLog) logLine('监控已停止。', 'warn');
    }

    $('startBtn').addEventListener('click', () => startMonitor(false));
    $('onceBtn').addEventListener('click', () => startMonitor(true));
    $('stopBtn').addEventListener('click', () => stopSession(true));
    $('clearBtn').addEventListener('click', () => { state.codes = []; $('codeCount').textContent = '0'; renderCodes(); $('logs').innerHTML = ''; });
    $('reloadAccounts').addEventListener('click', loadAccounts);
    $('accountLines').addEventListener('input', loadAccounts);

    loadAccounts();
    renderCodes();
  </script>
</body>
</html>
"""


def json_response(handler, status, payload):
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.send_header("Access-Control-Allow-Origin", "*")
    handler.send_header("Access-Control-Allow-Headers", "Content-Type")
    handler.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
    handler.end_headers()
    handler.wfile.write(body)


def html_response(handler, content):
    body = content.encode("utf-8")
    handler.send_response(200)
    handler.send_header("Content-Type", "text/html; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.send_header("Cache-Control", "no-store")
    handler.end_headers()
    handler.wfile.write(body)


def read_json_payload(handler):
    length = int(handler.headers.get("Content-Length", "0") or 0)
    raw = handler.rfile.read(length) if length > 0 else b"{}"
    try:
        return json.loads(raw.decode("utf-8")) if raw else {}
    except Exception as exc:
        raise RuntimeError(f"Invalid JSON payload: {exc}") from exc


def payload_list(value):
    if isinstance(value, list):
        return [str(item).strip() for item in value if str(item).strip()]
    return [item.strip() for item in re.split(r"[\n,;]+", str(value or "")) if item.strip()]


def payload_emails(value):
    if isinstance(value, list):
        return core.split_emails(value)
    return core.split_emails([value])


def load_accounts_from_payload(accounts_path, payload):
    account_lines = str(payload.get("accountLines") or payload.get("account_lines") or "").strip()
    if account_lines:
        raw_accounts, errors = core.parse_account_lines(account_lines)
        if errors:
            raise RuntimeError("账号行格式错误：" + " | ".join(errors[:5]))
        accounts = []
        for raw_account in raw_accounts:
            account = core.normalize_account(raw_account)
            if account and account["enabled"]:
                accounts.append(account)
        if not accounts:
            raise RuntimeError("没有可用账号行，请使用 邮箱----密码----clientId----refreshToken 格式。")
        return {
            "configData": None,
            "accounts": accounts,
            "containerName": "account-lines",
            "source": "input",
        }

    loaded = load_public_accounts(accounts_path)
    loaded["source"] = accounts_path
    return loaded


def bool_payload(payload, key, default=False):
    value = payload.get(key, default)
    if isinstance(value, bool):
        return value
    return str(value or "").strip().lower() in {"1", "true", "yes", "on"}


def int_payload(payload, key, default, lower=None, upper=None):
    try:
        value = int(float(payload.get(key, default)))
    except (TypeError, ValueError):
        value = default
    if lower is not None:
        value = max(lower, value)
    if upper is not None:
        value = min(upper, value)
    return value


def float_payload(payload, key, default, lower=None, upper=None):
    try:
        value = float(payload.get(key, default))
    except (TypeError, ValueError):
        value = default
    if lower is not None:
        value = max(lower, value)
    if upper is not None:
        value = min(upper, value)
    return value


def public_account(account):
    return {
        "id": account.get("id") or account.get("email") or "",
        "email": account.get("email") or "",
        "aliases": account.get("aliases") or [],
        "hasClientId": bool(account.get("clientId")),
        "hasRefreshToken": bool(account.get("refreshToken")),
        "enabled": account.get("enabled") is not False,
    }


def load_public_accounts(accounts_path):
    config_data, accounts, container_name = core.load_accounts(accounts_path)
    return {
        "configData": config_data,
        "accounts": accounts,
        "containerName": container_name,
    }


class MonitorSession:
    def __init__(self, accounts_path, payload):
        loaded = load_accounts_from_payload(accounts_path, payload)
        self.id = uuid.uuid4().hex
        self.accounts_path = accounts_path
        self.config_data = loaded["configData"]
        self.accounts = loaded["accounts"]
        self.source = loaded.get("source") or accounts_path
        self.created_ms = core.current_timestamp_ms()
        self.lock = threading.Lock()
        self.output = str(payload.get("output") or "codes.jsonl").strip() or "codes.jsonl"
        self.no_save_refresh_token = bool_payload(payload, "noSaveRefreshToken", False)
        self.exit_after_all = bool_payload(payload, "exitAfterAll", False)
        self.timeout = float_payload(payload, "timeout", 0.0, lower=0.0)
        self.deadline_monotonic = time.monotonic() + self.timeout if self.timeout > 0 else None
        self.deadline_at = int(time.time() * 1000 + self.timeout * 1000) if self.timeout > 0 else 0
        self.workers = int_payload(payload, "workers", 4, lower=1, upper=16)

        emails = payload_emails(payload.get("emails") or payload.get("email") or [])
        if not emails and loaded.get("containerName") == "account-lines":
            emails = [account["email"] for account in self.accounts]
        if not emails:
            raise RuntimeError("请输入至少一个账号行。")

        self.monitors = []
        missing = []
        incomplete = []
        for target in emails:
            account = core.find_account_for_email(self.accounts, target)
            if not account:
                missing.append(target)
                continue
            if not account.get("clientId") or not account.get("refreshToken"):
                incomplete.append(target)
                continue
            self.monitors.append({"targetEmail": target, "account": account})
        if missing:
            raise RuntimeError("找不到这些邮箱的账号配置：" + ", ".join(missing))
        if incomplete:
            raise RuntimeError("这些邮箱缺少 clientId 或 refreshToken：" + ", ".join(incomplete))

        self.args = SimpleNamespace(
            mailboxes=[core.normalize_mailbox_label(item) for item in core.split_values([payload.get("mailboxes") or "INBOX,Junk"])] or ["INBOX", "Junk"],
            top=int_payload(payload, "top", 10, lower=1, upper=50),
            transport=str(payload.get("transport") or "auto").strip().lower() if str(payload.get("transport") or "auto").strip().lower() in {"auto", "graph", "outlook", "imap"} else "auto",
            sender=payload_list(payload.get("sender") or []),
            subject=payload_list(payload.get("subject") or []),
            keyword=payload_list(payload.get("keyword") or []),
            strict_recipient=bool_payload(payload, "strictRecipient", False),
        )
        self.patterns = core.build_code_patterns(
            core.normalize_code_lengths(payload.get("codeLengths") or "6"),
            payload_list(payload.get("pattern") or []),
        )

        if bool_payload(payload, "includeExisting", False):
            self.since_timestamp_ms = 0
        else:
            since_minutes = float_payload(payload, "sinceMinutes", 0.0, lower=0.0)
            grace_seconds = float_payload(payload, "graceSeconds", 30.0, lower=0.0)
            if since_minutes > 0:
                self.since_timestamp_ms = self.created_ms - int(since_minutes * 60 * 1000)
            else:
                self.since_timestamp_ms = self.created_ms - int(grace_seconds * 1000)

        self.seen_messages_by_target = {item["targetEmail"]: set() for item in self.monitors}
        self.seen_codes = set()
        self.found_targets = set()

    def to_public(self):
        return {
            "sessionId": self.id,
            "targets": [item["targetEmail"] for item in self.monitors],
            "mailboxes": self.args.mailboxes,
            "transport": self.args.transport,
            "sinceTimestamp": self.since_timestamp_ms,
            "sinceDateTime": core.timestamp_to_iso(self.since_timestamp_ms),
            "deadlineAt": self.deadline_at,
            "source": self.source,
        }

    def is_timed_out(self):
        return bool(self.deadline_monotonic and time.monotonic() >= self.deadline_monotonic)

    def active_monitors(self):
        if not self.exit_after_all:
            return list(self.monitors)
        return [item for item in self.monitors if item["targetEmail"] not in self.found_targets]


def create_session(accounts_path, payload):
    session = MonitorSession(accounts_path, payload)
    with SESSIONS_LOCK:
        SESSIONS[session.id] = session
    return session


def get_session(session_id):
    with SESSIONS_LOCK:
        return SESSIONS.get(session_id)


def delete_session(session_id):
    with SESSIONS_LOCK:
        return SESSIONS.pop(session_id, None)


def fetch_monitor_messages(monitor, args):
    result = core.collect_messages(monitor["account"], args.mailboxes, args.top, transport=args.transport)
    return monitor, result


def poll_session(session):
    if session.is_timed_out():
        return {
            "busy": False,
            "timedOut": True,
            "completed": False,
            "events": [],
            "checks": [],
            "errors": [],
        }

    if not session.lock.acquire(blocking=False):
        return {
            "busy": True,
            "timedOut": False,
            "completed": False,
            "events": [],
            "checks": [],
            "errors": [],
        }

    try:
        active_monitors = session.active_monitors()
        if not active_monitors:
            return {
                "busy": False,
                "timedOut": session.is_timed_out(),
                "completed": True,
                "events": [],
                "checks": [],
                "errors": [],
            }

        events = []
        checks = []
        errors = []
        changed_tokens = False
        max_workers = min(session.workers, len(active_monitors))

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = [executor.submit(fetch_monitor_messages, monitor, session.args) for monitor in active_monitors]
            for future in as_completed(futures):
                try:
                    monitor, result = future.result()
                except Exception as exc:
                    target = "unknown"
                    for candidate_future, candidate_monitor in zip(futures, active_monitors):
                        if candidate_future is future:
                            target = candidate_monitor["targetEmail"]
                            break
                    errors.append({"targetEmail": target, "error": core.compact_text(exc)})
                    continue

                target = monitor["targetEmail"]
                account = monitor["account"]
                if not session.no_save_refresh_token and core.set_account_refresh_token(account, result.get("nextRefreshToken")):
                    changed_tokens = True

                found = core.scan_messages_for_codes(
                    result.get("messages") or [],
                    target,
                    account,
                    session.args,
                    session.seen_messages_by_target[target],
                    session.seen_codes,
                    session.since_timestamp_ms,
                    session.patterns,
                )
                for event in found:
                    event["transport"] = result.get("transport") or ""
                    event["tokenStrategy"] = result.get("tokenStrategy") or ""
                    session.found_targets.add(event["targetEmail"])
                events.extend(found)
                checks.append({
                    "targetEmail": target,
                    "accountEmail": account.get("email") or "",
                    "transport": result.get("transport") or "",
                    "messageCount": len(result.get("messages") or []),
                    "codeCount": len(found),
                })

        if changed_tokens and session.config_data is not None:
            with CONFIG_SAVE_LOCK:
                core.save_accounts_config(session.accounts_path, session.config_data)
        if events:
            core.append_events(session.output, events)

        completed = session.exit_after_all and len(session.found_targets) >= len(session.monitors)
        return {
            "busy": False,
            "timedOut": session.is_timed_out(),
            "completed": completed,
            "events": events,
            "checks": checks,
            "errors": errors,
            "foundTargets": sorted(session.found_targets),
            "targetCount": len(session.monitors),
        }
    finally:
        session.lock.release()


class WebMonitorHandler(BaseHTTPRequestHandler):
    accounts_path = "accounts.json"

    def log_message(self, fmt, *args):
        print(f"[WebMonitor] {self.address_string()} {fmt % args}", flush=True)

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
        self.end_headers()

    def do_GET(self):
        path = urlparse(self.path).path
        if path in {"/", "/index.html"}:
            html_response(self, INDEX_HTML)
            return
        if path == "/api/accounts":
            try:
                loaded = load_public_accounts(self.accounts_path)
                json_response(self, 200, {
                    "ok": True,
                    "accountsFile": self.accounts_path,
                    "containerName": loaded["containerName"],
                    "accounts": [public_account(item) for item in loaded["accounts"]],
                })
            except Exception as exc:
                json_response(self, 200, {
                    "ok": True,
                    "accountsFile": self.accounts_path,
                    "containerName": "missing",
                    "accounts": [],
                    "warning": str(exc),
                })
            return
        json_response(self, 404, {"ok": False, "error": "Not found"})

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            payload = read_json_payload(self)
            if path == "/api/sessions":
                session = create_session(self.accounts_path, payload)
                json_response(self, 200, {"ok": True, **session.to_public()})
                return

            match = re.fullmatch(r"/api/sessions/([A-Fa-f0-9]+)/poll", path)
            if match:
                session = get_session(match.group(1))
                if not session:
                    json_response(self, 404, {"ok": False, "error": "Session not found"})
                    return
                json_response(self, 200, {"ok": True, **poll_session(session)})
                return

            json_response(self, 404, {"ok": False, "error": "Not found"})
        except Exception as exc:
            json_response(self, 500, {"ok": False, "error": str(exc)})

    def do_DELETE(self):
        path = urlparse(self.path).path
        match = re.fullmatch(r"/api/sessions/([A-Fa-f0-9]+)", path)
        if match:
            delete_session(match.group(1))
            json_response(self, 200, {"ok": True})
            return
        json_response(self, 404, {"ok": False, "error": "Not found"})


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Start the local Hotmail/Outlook code monitor web UI.")
    parser.add_argument("--host", default=DEFAULT_HOST, help="Host to listen on. Defaults to 127.0.0.1.")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Port to listen on. Defaults to 8765.")
    parser.add_argument("--accounts", default="accounts.json", help="Path to accounts JSON. Defaults to accounts.json.")
    parser.add_argument("--no-open", action="store_true", help="Do not open the browser automatically.")
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    if args.port < 1 or args.port > 65535:
        raise RuntimeError(f"Invalid port: {args.port}")

    WebMonitorHandler.accounts_path = args.accounts
    server = ThreadingHTTPServer((args.host, args.port), WebMonitorHandler)
    url = f"http://{args.host}:{args.port}/"
    print(f"Hotmail/Outlook code monitor web UI: {url}", flush=True)
    print(f"Accounts file: {args.accounts}", flush=True)
    if not args.no_open:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"[FATAL] {exc}", flush=True)
        raise SystemExit(1)
