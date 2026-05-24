/* =====================================================
   taskpane.js — 主逻辑
   阶段4+5：完整脱密→导出→还原流程
   ===================================================== */

/* --------------------------------------------------
   Office 初始化
   -------------------------------------------------- */
Office.onReady(function (info) {
  if (info.host !== Office.HostType.Word) {
    hide('loading-state'); show('error-state');
    setText('error-message', '此插件只能在 Microsoft Word 中使用。');
    return;
  }
  hide('loading-state'); show('main-content');
  bindEvents();
  I18n.applyAll();
  _initAIMode();

  if (MappingTable.load()) renderList();
  updateStatBar();
});

/* --------------------------------------------------
   事件绑定
   -------------------------------------------------- */
function bindEvents() {
  // 步骤导航
  document.querySelectorAll('.step-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      switchStep(btn.getAttribute('data-step'));
    });
  });

  // 步骤1
  document.getElementById('btn-scan').addEventListener('click', doAutoScan);
  document.getElementById('btn-refresh-selection').addEventListener('click', refreshSelection);
  document.getElementById('btn-add-mark').addEventListener('click', doManualMark);
  document.getElementById('btn-clear-all').addEventListener('click', function () {
    // 用两次点击确认代替 confirm 弹窗（Word 插件中 confirm 被屏蔽）
    var btn = document.getElementById('btn-clear-all');
    if (btn.dataset.confirming === 'true') {
      MappingTable.clear(); renderList(); updateStatBar(); hideStatus('scan-status');
      btn.dataset.confirming = 'false';
      btn.textContent = I18n.t('list.clear');
    } else {
      btn.dataset.confirming = 'true';
      btn.textContent = I18n.t('list.clear.confirm');
      setTimeout(function () { btn.dataset.confirming = 'false'; btn.textContent = I18n.t('list.clear'); }, 3000);
    }
  });
  // AI 模式切换
  document.querySelectorAll('input[name="ai-mode"]').forEach(function (radio) {
    radio.addEventListener('change', function () {
      var ollamaCfg = document.getElementById('ollama-config');
      if (this.value === 'ollama') {
        ollamaCfg.classList.remove('hidden');
      } else {
        ollamaCfg.classList.add('hidden');
      }
      localStorage.setItem('word_redactor_ai_mode', this.value);
    });
  });
  document.getElementById('btn-check-ollama').addEventListener('click', doCheckOllama);
  document.getElementById('ollama-model-input').addEventListener('change', function () {
    localStorage.setItem('word_redactor_ollama_model', this.value.trim());
  });

  document.getElementById('manual-text-input').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') doManualMark();
  });
  document.getElementById('whitelist-text-input').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') doAddWhitelist();
  });
  document.getElementById('btn-toggle-memory').addEventListener('click', toggleMemoryList);
  document.getElementById('btn-toggle-whitelist').addEventListener('click', toggleWhitelistPanel);
  document.getElementById('btn-refresh-whitelist-sel').addEventListener('click', refreshWhitelistSelection);
  document.getElementById('btn-add-whitelist').addEventListener('click', doAddWhitelist);
  document.getElementById('btn-export-json').addEventListener('click', doExportJSON);
  document.getElementById('btn-import-json').addEventListener('click', toggleImportBox);
  document.getElementById('btn-confirm-import').addEventListener('click', doImportJSON);

  // 步骤2
  document.getElementById('btn-generate-redline').addEventListener('click', doGenerateRedline);
  document.getElementById('btn-add-supplement').addEventListener('click', doAddSupplement);
  document.getElementById('btn-apply-supplement').addEventListener('click', doApplySupplement);
  document.getElementById('supplement-text-input').addEventListener('keydown', function (e) {
    if (e.key === 'Enter') doAddSupplement();
  });

  // 步骤3
  document.getElementById('btn-read-redacted').addEventListener('click', doReadRedacted);
  document.getElementById('btn-copy-with-prompt').addEventListener('click', function () { doCopyFromDoc(true); });
  document.getElementById('btn-copy-no-prompt').addEventListener('click', function () { doCopyFromDoc(false); });
  document.getElementById('btn-save-as-new').addEventListener('click', doSaveAsNew);

  // 步骤4
  document.getElementById('btn-restore-in-doc').addEventListener('click', doRestoreInDoc);
  document.getElementById('btn-restore-text').addEventListener('click', doRestoreText);
  document.getElementById('btn-copy-restored').addEventListener('click', doCopyRestored);

  // 语言切换
  document.getElementById('btn-lang').addEventListener('click', function () {
    I18n.toggle();
    // 同步"清空全部"按钮的文字（如果正处于确认状态则保持不动）
    var clearBtn = document.getElementById('btn-clear-all');
    if (clearBtn && clearBtn.dataset.confirming !== 'true') {
      clearBtn.textContent = I18n.t('list.clear');
    }
  });
}

/* --------------------------------------------------
   步骤切换
   -------------------------------------------------- */
function switchStep(step) {
  document.querySelectorAll('.step-btn').forEach(function (b) { b.classList.remove('active'); });
  document.querySelectorAll('.step-content').forEach(function (c) { c.classList.add('hidden'); });
  document.querySelector('[data-step="' + step + '"]').classList.add('active');
  var el = document.getElementById('step-' + step);
  if (el) el.classList.remove('hidden');
  if (step === '2') renderRedlineSummary();
}

/* ============================================================
   步骤1：识别
   ============================================================ */

function doAutoScan() {
  // 如果映射表有旧数据，先让用户选择
  var existingItems = MappingTable.getAll();
  if (existingItems.length > 0 && !window._scanConfirmed) {
    showOldDataPrompt(existingItems.length);
    return;
  }
  window._scanConfirmed = false;

  var btn = document.getElementById('btn-scan');
  var aiMode = getAIMode();
  btn.disabled = true; btn.textContent = I18n.t('scan.btn.running');
  showStatus('scan-status', '① 正在读取文档...', 'info');

  Word.run(function (context) {
    var body = context.document.body;
    context.load(body, 'text');
    return context.sync().then(function () {
      var text = body.text;
      window._currentScanText = text; // 供 _finishScan 做子集去重
      if (!text || text.trim() === '') {
        showStatus('scan-status', '⚠️ 文档为空', 'warning');
        btn.disabled = false; btn.textContent = I18n.t('scan.btn'); return;
      }

      // ===== 长文档提示 =====
      var charCount = text.length;
      var estPages = Math.round(charCount / 750);
      window._longDocWarning = null;
      window._longDocWarningLevel = null;
      if (aiMode !== 'none' && charCount >= 187500) {      // ~250页
        if (aiMode === 'bert') {
          window._longDocWarning =
            '文档约 ' + estPages + ' 页（' + Math.round(charCount / 10000) + ' 万字），' +
            'BERT 识别预计需要 5 分钟以上。建议切换为"关闭"或使用 Ollama 模式。';
        } else {
          window._longDocWarning =
            '文档约 ' + estPages + ' 页，Ollama 处理时间取决于设备性能（CPU 约 10-30 分钟，Apple Silicon 约 2-5 分钟）。';
        }
        window._longDocWarningLevel = 'warning';
      } else if (aiMode === 'bert' && charCount >= 112500) { // ~150页
        window._longDocWarning =
          '文档约 ' + estPages + ' 页，BERT 识别预计需要 2-4 分钟。';
        window._longDocWarningLevel = 'info';
      }

      var countMap = {};
      var totalAdded = 0;
      var report = [];

      // ===== 第一步：正则识别（跳过白名单）=====
      showStatus('scan-status', '② 正则规则扫描中...', 'info');
      var regexMatches = Redactor.scanText(text).filter(function (m) {
        return !MappingTable.isWhitelisted(m.original);
      });
      var regexAdded = 0;
      regexMatches.forEach(function (m) {
        countMap[m.original] = (countMap[m.original] || 0) + 1;
        var isNew = !MappingTable.getAll().find(function (i) { return i.original === m.original; });
        MappingTable.add(m.original, m.category, 'auto');
        if (isNew) regexAdded++;
      });
      totalAdded += regexAdded;
      report.push('正则规则：发现 ' + regexMatches.length + ' 处，新增 ' + regexAdded + ' 条');

      // ===== 第二步：记忆库扫描（跳过白名单）=====
      showStatus('scan-status', '③ 记忆库匹配中...', 'info');
      var memMatches = MappingTable.scanMemory(text).filter(function (m) {
        return !MappingTable.isWhitelisted(m.original);
      });
      var memAdded = 0;
      memMatches.forEach(function (m) {
        countMap[m.original] = (countMap[m.original] || 0) + 1;
        var isNew = !MappingTable.getAll().find(function (i) { return i.original === m.original; });
        if (isNew) {
          MappingTable.add(m.original, m.category, 'memory');
          memAdded++;
        }
      });
      // 去重计数
      var memKeywords = {};
      memMatches.forEach(function (m) { memKeywords[m.original] = true; });
      totalAdded += memAdded;
      var memCount = Object.keys(memKeywords).length;
      if (memCount > 0 || MappingTable.getMemoryList().length > 0) {
        report.push('记忆库：匹配 ' + memCount + ' 个关键词，新增 ' + memAdded + ' 条（库中共 ' + MappingTable.getMemoryList().length + ' 个记忆词）');
      }

      // 补充所有已有项的出现次数
      MappingTable.getAll().forEach(function (item) {
        if (!(item.original in countMap)) {
          var c = countOccurrences(text, item.original);
          if (c > 0) countMap[item.original] = c;
        }
      });
      window._hitCounts = countMap;
      renderList(); updateStatBar();

      // ===== 第三步：AI 识别 =====
      if (aiMode === 'none') {
        report.push('AI 识别：已关闭');
        _finishScan(btn, totalAdded, report);
        return;
      }

      if (aiMode === 'ollama') {
        _runOllamaPhase(text, btn, totalAdded, countMap, report);
        return;
      }

      // BERT 模式
      if (!NER.isReady()) {
        showStatus('scan-status', '④ 正在加载 BERT 模型（首次约需 1-2 分钟）...', 'info');
        NER.load(function (msg) {
          showStatus('scan-status', '④ ' + msg, 'info');
        }).then(function (success) {
          if (success) {
            _runAIPhase(text, btn, totalAdded, countMap, report);
          } else {
            report.push('BERT 识别：模型加载失败（' + (NER.getError() || '未知错误') + '），已跳过');
            _finishScan(btn, totalAdded, report);
          }
        });
      } else {
        _runAIPhase(text, btn, totalAdded, countMap, report);
      }
    });
  }).catch(function (err) {
    showStatus('scan-status', '❌ 失败：' + err.message, 'error');
    btn.disabled = false; btn.textContent = I18n.t('scan.btn');
  });
}

function _runAIPhase(text, btn, totalAdded, countMap, report) {
  var totalSegs = Math.ceil(text.length / 450);
  showStatus('scan-status', '④ AI 分析中... 第 1 / ' + totalSegs + ' 段', 'info');

  NER.recognize(text, function (cur, total) {
    showStatus('scan-status', '④ AI 分析中... 第 ' + cur + ' / ' + total + ' 段', 'info');
  }).then(function (entities) {
    var aiAdded = 0;
    entities.forEach(function (ent) {
      if (MappingTable.isWhitelisted(ent.original)) return;
      if (Redactor.isLegalStopword(ent.original)) return;
      if (_isSpuriousEntity(ent.original, ent.category)) return;
      var isNew = !MappingTable.getAll().find(function (i) { return i.original === ent.original; });
      if (isNew) {
        MappingTable.add(ent.original, ent.category, 'ai');
        aiAdded++;
        var c = countOccurrences(text, ent.original);
        if (c > 0) countMap[ent.original] = c;
      }
    });
    window._hitCounts = countMap;
    totalAdded += aiAdded;
    report.push('AI 识别：发现 ' + entities.length + ' 个实体，新增 ' + aiAdded + ' 条');
    renderList(); updateStatBar();
    _finishScan(btn, totalAdded, report);
  }).catch(function (err) {
    report.push('AI 识别：出错（' + err.message + '），已跳过');
    _finishScan(btn, totalAdded, report);
  });
}

function _finishScan(btn, totalAdded, report) {
  // ── 子集去重（移除被更长实体包含的冗余短实体）──
  var dedupText = window._currentScanText || '';
  if (dedupText) {
    var removed = MappingTable.removeSubsumedEntities(dedupText);
    if (removed > 0) {
      report.push('子集去重：已移除 ' + removed + ' 条被更长实体包含的重复项');
      renderList(); updateStatBar();
    }
  }

  btn.disabled = false; btn.textContent = I18n.t('scan.btn');
  var msg = '✅ 识别完成！共新增 ' + totalAdded + ' 条标记。\n\n' + report.join('\n');
  var statusType = totalAdded > 0 ? 'success' : 'info';
  if (window._longDocWarning) {
    msg += '\n\n' + window._longDocWarning;
    if (window._longDocWarningLevel === 'warning') statusType = 'warning';
    window._longDocWarning = null;
    window._longDocWarningLevel = null;
  }
  showStatus('scan-status', msg, statusType);
}

function refreshSelection() {
  Word.run(function (context) {
    var sel = context.document.getSelection();
    context.load(sel, 'text');
    return context.sync().then(function () {
      var text = sel.text ? sel.text.trim() : '';
      var el = document.getElementById('selected-text-preview');
      if (text) { el.textContent = text.length > 38 ? text.substring(0,38) + '…' : text; el.classList.remove('empty'); }
      else { el.textContent = '（未选中文字）'; el.classList.add('empty'); }
    });
  }).catch(function () {});
}

function doManualMark() {
  // 优先使用文字输入框；输入框为空时再从 Word 选区读取
  var inputText = document.getElementById('manual-text-input').value.trim();
  if (inputText) {
    _applyManualMark(inputText);
    document.getElementById('manual-text-input').value = '';
    return;
  }
  Word.run(function (context) {
    var sel = context.document.getSelection();
    context.load(sel, 'text');
    return context.sync().then(function () {
      var text = sel.text ? sel.text.trim() : '';
      if (!text) { showStatus('manual-mark-result', '⚠️ 请先在 Word 中选中文字，或在输入框中直接输入', 'warning'); return; }
      _applyManualMark(text);
      var el = document.getElementById('selected-text-preview');
      el.textContent = '（未选中文字）'; el.classList.add('empty');
    });
  }).catch(function (err) { showStatus('manual-mark-result', '❌ ' + err.message, 'error'); });
}

function _applyManualMark(text) {
  var existing = MappingTable.getAll().find(function (i) { return i.original === text; });
  if (existing) { showStatus('manual-mark-result', '⚠️ "' + text + '" 已标记为 ' + existing.placeholder, 'warning'); return; }
  var category = document.getElementById('category-select').value;
  var ph = MappingTable.add(text, category, 'manual');
  MappingTable.remember(text, category);
  showStatus('manual-mark-result', '✅ ' + text + ' → ' + ph + '（已加入记忆库）', 'success');
  renderList(); updateStatBar();
}

function renderList() {
  window._jumpCounters = {}; // 列表变化时重置跳转计数器
  var items = MappingTable.getAll();
  var listEl = document.getElementById('items-list');
  var clearBtn = document.getElementById('btn-clear-all');
  if (items.length === 0) {
    var emptyText = I18n.t('list.empty').replace('\n', '<br>');
    listEl.innerHTML = '<div class="empty-hint">' + emptyText + '</div>';
    clearBtn.classList.add('hidden'); return;
  }
  clearBtn.classList.remove('hidden');
  var counts = window._hitCounts || {};
  var html = '';
  items.forEach(function (item) {
    var cfg = Redactor.getCategoryConfig(item.category);
    var short = item.original.length > 20 ? item.original.substring(0,20) + '…' : item.original;
    var hitCount = counts[item.original];
    var hitTag = hitCount ? '<span class="item-count">' + hitCount + '处</span>' : '';
    html += '<div class="item-row" data-original="' + escapeAttr(item.original) + '" title="' + escapeAttr(I18n.t('jump.tooltip')) + '">' +
      '<span class="item-badge cat-change-btn" data-id="' + item.id + '" style="background:' + cfg.color + '" title="' + escapeAttr(I18n.t('supplement.cat.change')) + '">' + cfg.label + '</span>' +
      '<span class="item-original">' + escapeHtml(short) + '</span>' +
      hitTag +
      '<span class="item-placeholder">' + escapeHtml(item.placeholder) + '</span>' +
      '<button class="item-delete" data-id="' + item.id + '">×</button></div>';
  });
  listEl.innerHTML = html;
  listEl.querySelectorAll('.item-delete').forEach(function (btn) {
    btn.addEventListener('click', function (e) {
      e.stopPropagation();
      MappingTable.removeById(parseInt(btn.getAttribute('data-id')));
      renderList(); updateStatBar();
    });
  });
  // 徽章点击 → 修改类别
  listEl.querySelectorAll('.cat-change-btn').forEach(function (badge) {
    badge.addEventListener('click', function (e) {
      e.stopPropagation();
      showCatDropdown(badge, parseInt(badge.getAttribute('data-id')));
    });
  });
  // 点击跳转：跳到文档中该词的第一处位置
  listEl.querySelectorAll('.item-row').forEach(function (row) {
    row.addEventListener('click', function (e) {
      if (e.target.classList.contains('item-delete')) return;
      if (e.target.classList.contains('cat-change-btn')) return;
      doJumpToItem(row, row.getAttribute('data-original'));
    });
  });
}

function doExportJSON() {
  if (MappingTable.getAll().length === 0) { showStatus('json-result', '⚠️ 映射表为空', 'warning'); return; }
  var json = MappingTable.exportJSON();
  navigator.clipboard.writeText(json).then(function () {
    showStatus('json-result', '✅ 已复制到剪贴板（' + MappingTable.getAll().length + ' 条）', 'success');
  }).catch(function () {
    document.getElementById('json-textarea').value = json;
    document.getElementById('json-textarea').classList.remove('hidden');
    showStatus('json-result', '✅ 已显示在下方，请手动复制', 'success');
  });
}
function toggleImportBox() {
  var ta = document.getElementById('json-textarea');
  var btn = document.getElementById('btn-confirm-import');
  if (ta.classList.contains('hidden')) { ta.value = ''; ta.classList.remove('hidden'); btn.classList.remove('hidden'); ta.focus(); }
  else { ta.classList.add('hidden'); btn.classList.add('hidden'); }
}
function doImportJSON() {
  var jsonStr = document.getElementById('json-textarea').value.trim();
  if (!jsonStr) { showStatus('json-result', '⚠️ 请先粘贴 JSON', 'warning'); return; }
  try {
    var count = MappingTable.importJSON(jsonStr);
    showStatus('json-result', '✅ 导入 ' + count + ' 条', 'success');
    document.getElementById('json-textarea').classList.add('hidden');
    document.getElementById('btn-confirm-import').classList.add('hidden');
    renderList(); updateStatBar();
  } catch (e) { showStatus('json-result', '❌ JSON 格式错误', 'error'); }
}

/* ============================================================
   步骤2：生成 Redline
   ============================================================ */

function renderRedlineSummary() {
  var items = MappingTable.getAll();
  var el = document.getElementById('redline-summary');
  if (items.length === 0) { el.innerHTML = '<span class="hint">请先在"1.识别"中完成标记。</span>'; return; }
  var html = '';
  items.forEach(function (item) {
    var cfg = Redactor.getCategoryConfig(item.category);
    var short = item.original.length > 22 ? item.original.substring(0,22) + '…' : item.original;
    html += '<div class="redline-item-row">' +
      '<span class="item-badge" style="background:' + cfg.color + '">' + cfg.label + '</span>' +
      '<span style="font-size:12px">' + escapeHtml(short) + '</span>' +
      '<span class="redline-count">→ ' + escapeHtml(item.placeholder) + '</span></div>';
  });
  el.innerHTML = html;
}

function doGenerateRedline() {
  var items = MappingTable.getAll();
  if (items.length === 0) { showStatus('redline-status', '⚠️ 没有标记项', 'warning'); return; }

  var btn = document.getElementById('btn-generate-redline');
  btn.disabled = true; btn.textContent = I18n.t('redline.btn.running');
  showStatus('redline-status', '正在对文档应用修订...', 'info');

  var sortedItems = items.slice().sort(function (a, b) { return b.original.length - a.original.length; });

  Word.run(function (context) {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    var searches = sortedItems.map(function (item) {
      var results = context.document.body.search(item.original, { matchCase: true });
      context.load(results, 'items');
      return { item: item, results: results };
    });
    return context.sync().then(function () {
      var total = 0;
      searches.forEach(function (s) {
        total += s.results.items.length;
        s.results.items.forEach(function (range) {
          range.insertText(s.item.placeholder, Word.InsertLocation.replace);
        });
      });
      return context.sync().then(function () {
        btn.disabled = false; btn.textContent = I18n.t('redline.btn.done');
        if (total === 0) { showStatus('redline-status', '⚠️ 未找到原文，请确认文档内容与标记一致', 'warning'); }
        else { showStatus('redline-status', '✅ 完成！共替换 ' + total + ' 处。\n请在"审阅"菜单中查看修订，确认后"接受所有修订"。', 'success'); }
      });
    });
  }).catch(function (err) {
    showStatus('redline-status', '❌ ' + err.message, 'error');
    btn.disabled = false; btn.textContent = I18n.t('redline.btn');
  });
}

/* ============================================================
   步骤3：导出
   ============================================================ */

function doReadRedacted() {
  Word.run(function (context) {
    var body = context.document.body;
    context.load(body, 'text');
    return context.sync().then(function () {
      var text = body.text;
      var el = document.getElementById('redacted-preview');
      if (!text || text.trim() === '') {
        el.textContent = '（文档为空）';
        el.className = 'result-box warning';
      } else {
        var preview = text.length > 500 ? text.substring(0,500) + '\n…（共 ' + text.length + ' 字）' : text;
        el.textContent = preview;
        el.className = 'result-box success';
      }
      el.classList.remove('hidden');
    });
  }).catch(function (err) {
    var el = document.getElementById('redacted-preview');
    el.textContent = '❌ ' + err.message; el.className = 'result-box error'; el.classList.remove('hidden');
  });
}

function doCopyFromDoc(withPrompt) {
  Word.run(function (context) {
    var body = context.document.body;
    context.load(body, 'text');
    return context.sync().then(function () {
      var text = body.text;
      if (!text || text.trim() === '') { showStatus('copy-status', '⚠️ 文档为空', 'warning'); return; }

      var promptText = document.getElementById('ai-prompt-text').value.trim();
      var finalText = withPrompt ? (promptText + '\n' + text) : text;

      navigator.clipboard.writeText(finalText).then(function () {
        showStatus('copy-status',
          withPrompt
            ? '✅ 已复制全文（含提示词），共 ' + finalText.length + ' 字。直接粘贴给 AI。'
            : '✅ 已复制全文，共 ' + text.length + ' 字。',
          'success');
      }).catch(function () {
        showStatus('copy-status', '⚠️ 自动复制失败，请用 Cmd+A 全选后 Cmd+C 复制', 'warning');
      });
    });
  }).catch(function (err) { showStatus('copy-status', '❌ ' + err.message, 'error'); });
}

function doSaveAsNew() {
  showStatus('copy-status', '💡 请使用 Word 的"文件 → 另存为"将当前脱密文档保存为新文件。\n这样原文档不受影响，新文件就是脱密版。', 'info');
}

/* ============================================================
   步骤4：还原
   ============================================================ */

/* 方式一：直接在文档中还原占位符 */
function doRestoreInDoc() {
  var items = MappingTable.getAll();
  if (items.length === 0) { showStatus('restore-status', '⚠️ 映射表为空，请先完成标记', 'warning'); return; }

  var btn = document.getElementById('btn-restore-in-doc');
  btn.disabled = true; btn.textContent = I18n.t('restore.in.doc.btn.running');
  showStatus('restore-status', '正在搜索文档中的占位符...', 'info');

  // 按占位符长度降序排列
  var sortedItems = items.slice().sort(function (a, b) { return b.placeholder.length - a.placeholder.length; });

  Word.run(function (context) {
    // 开启修订模式，让还原操作也以修订形式展示
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;

    var searches = sortedItems.map(function (item) {
      var results = context.document.body.search(item.placeholder, { matchCase: true });
      context.load(results, 'items');
      return { item: item, results: results };
    });

    return context.sync().then(function () {
      var total = 0;
      var notFound = [];
      var details = [];
      var hasMismatch = false;
      var hitCounts = window._hitCounts || {};

      searches.forEach(function (s) {
        var restoreCount = s.results.items.length;
        var scanCount = hitCounts[s.item.original] || 0;

        if (restoreCount > 0) {
          total += restoreCount;
          s.results.items.forEach(function (range) {
            range.insertText(s.item.original, Word.InsertLocation.replace);
          });
          var match = (scanCount > 0 && restoreCount === scanCount);
          if (scanCount > 0 && !match) hasMismatch = true;
          var tag = scanCount > 0 ? (match ? ' ✓' : ' ⚠') : '';
          var countInfo = scanCount > 0
            ? '识别' + scanCount + '处 / 还原' + restoreCount + '处' + tag
            : '还原' + restoreCount + '处';
          details.push(s.item.placeholder + ' → ' + s.item.original + '（' + countInfo + '）');
        } else {
          notFound.push(s.item.placeholder + '（识别' + (scanCount || '?') + '处 / 还原0处 ⚠）');
          hasMismatch = true;
        }
      });

      return context.sync().then(function () {
        btn.disabled = false; btn.textContent = I18n.t('restore.in.doc.btn');

        var detailText = details.length > 0 ? '\n\n还原明细：\n' + details.join('\n') : '';
        var notFoundText = notFound.length > 0 ? '\n\n未找到：\n' + notFound.join('\n') : '';

        if (total === 0) {
          showStatus('restore-status', '⚠️ 文档中未找到任何占位符。\n请确认文档中包含占位符文本。', 'warning');
        } else if (notFound.length === 0 && !hasMismatch) {
          showStatus('restore-status', '✅ 全部还原成功！共还原 ' + total + ' 处，数量完全一致。' + detailText + '\n\n请在"审阅"菜单查看修订，确认后"接受所有修订"。', 'success');
        } else {
          showStatus('restore-status',
            '⚠️ 还原完成，但有数量不一致。共还原 ' + total + ' 处。' + detailText + notFoundText +
            '\n\n标 ⚠ 的项目请手动核查。', 'warning');
        }
      });
    });
  }).catch(function (err) {
    showStatus('restore-status', '❌ ' + err.message, 'error');
    btn.disabled = false; btn.textContent = I18n.t('restore.in.doc.btn');
  });
}

/* 方式二：文本模式还原 */
function doRestoreText() {
  var input = document.getElementById('restore-input').value.trim();
  if (!input) { showStatus('restore-status', '⚠️ 请先粘贴 AI 的回复', 'warning'); return; }

  var result = MappingTable.restoreText(input);

  var previewEl = document.getElementById('restore-preview');
  var short = result.result.length > 500 ? result.result.substring(0,500) + '\n…' : result.result;
  previewEl.textContent = short;
  previewEl.className = 'result-box success';
  show('restore-result-section');

  // 缓存结果用于复制
  window._restoredText = result.result;

  if (result.unresolved.length === 0 && result.autoFixed.length === 0) {
    showStatus('restore-status', '✅ 全部还原成功！', 'success');
  } else {
    var msg = '';
    if (result.autoFixed.length > 0) msg += '自动修复 ' + result.autoFixed.length + ' 个被改写的占位符\n';
    if (result.unresolved.length > 0) {
      msg += '❌ 未还原：' + result.unresolved.join('、');
      previewEl.className = 'result-box warning';
    }
    showStatus('restore-status', '⚠️ ' + msg.trim(), 'warning');
  }
}

function doCopyRestored() {
  if (!window._restoredText) return;
  navigator.clipboard.writeText(window._restoredText).then(function () {
    showStatus('restore-status', '✅ 已复制到剪贴板', 'success');
  });
}

/* ============================================================
   统计栏
   ============================================================ */
function updateStatBar() {
  var items = MappingTable.getAll();
  var bar = document.getElementById('stats-bar');
  if (items.length === 0) { bar.classList.add('hidden'); return; }
  bar.classList.remove('hidden');
  var stats = MappingTable.getStats();
  var html = '<span class="stat-chip">' + I18n.t('stat.total') + ' ' + items.length + ' ' + I18n.t('stat.unit') + '</span>';
  Object.keys(stats).forEach(function (cat) {
    html += '<span class="stat-chip">' + (I18n.t('stat.' + cat) || cat) + ' ×' + stats[cat] + '</span>';
  });
  document.getElementById('stats-content').innerHTML = html;
}

/* ============================================================
   工具函数
   ============================================================ */
function show(id) { document.getElementById(id).classList.remove('hidden'); }
function hide(id) { document.getElementById(id).classList.add('hidden'); }
function setText(id, t) { document.getElementById(id).textContent = t; }
function hideStatus(id) { document.getElementById(id).classList.add('hidden'); }
function showStatus(id, msg, type) {
  var el = document.getElementById(id);
  el.textContent = msg; el.className = 'status-line ' + (type||'info'); el.classList.remove('hidden');
}

/**
 * 显示"映射表有旧数据"的页面内提示框
 */
function showOldDataPrompt(count) {
  var el = document.getElementById('scan-status');
  el.innerHTML =
    '<div style="line-height:1.8">' +
    '⚠️ 映射表中有 <b>' + count + ' 条</b>上次的记录。<br>' +
    '<div style="display:flex;gap:6px;margin-top:8px">' +
    '<button id="btn-scan-clear" style="flex:1;padding:7px;border:none;border-radius:5px;background:#f38ba8;color:#1e1e2e;font-weight:600;cursor:pointer">清空重来</button>' +
    '<button id="btn-scan-keep" style="flex:1;padding:7px;border:none;border-radius:5px;background:#a6e3a1;color:#1e1e2e;font-weight:600;cursor:pointer">保留并追加</button>' +
    '</div></div>';
  el.className = 'status-line warning';
  el.classList.remove('hidden');

  document.getElementById('btn-scan-clear').addEventListener('click', function () {
    MappingTable.clear(); renderList(); updateStatBar();
    window._scanConfirmed = true;
    doAutoScan();
  });
  document.getElementById('btn-scan-keep').addEventListener('click', function () {
    window._scanConfirmed = true;
    doAutoScan();
  });
}
/* ============================================================
   记忆库 UI
   ============================================================ */
function toggleMemoryList() {
  var list = document.getElementById('memory-list');
  var btn = document.getElementById('btn-toggle-memory');
  if (list.classList.contains('hidden')) {
    renderMemoryList();
    list.classList.remove('hidden');
    btn.textContent = '▲';
  } else {
    list.classList.add('hidden');
    btn.textContent = '▼';
  }
}

function renderMemoryList() {
  var items = MappingTable.getMemoryList();
  var el = document.getElementById('memory-list');
  if (items.length === 0) {
    el.innerHTML = '<div class="empty-hint">' + I18n.t('memory.empty') + '</div>';
    return;
  }
  var html = '';
  items.forEach(function (item) {
    var cfg = Redactor.getCategoryConfig(item.category);
    html += '<div class="item-row">' +
      '<span class="item-badge" style="background:' + cfg.color + '">' + I18n.t('stat.' + item.category) + '</span>' +
      '<span class="item-original">' + escapeHtml(item.keyword) + '</span>' +
      '<button class="item-delete mem-del" data-kw="' + escapeAttr(item.keyword) + '" title="×">×</button>' +
      '</div>';
  });
  el.innerHTML = html;
  el.querySelectorAll('.mem-del').forEach(function (btn) {
    btn.addEventListener('click', function () {
      MappingTable.forget(btn.getAttribute('data-kw'));
      renderMemoryList();
    });
  });
}

/* ============================================================
   白名单 UI
   ============================================================ */
function toggleWhitelistPanel() {
  var list = document.getElementById('whitelist-list');
  var btn = document.getElementById('btn-toggle-whitelist');
  if (list.classList.contains('hidden')) {
    renderWhitelistUI();
    list.classList.remove('hidden');
    btn.textContent = '▲';
  } else {
    list.classList.add('hidden');
    btn.textContent = '▼';
  }
}

function refreshWhitelistSelection() {
  Word.run(function (context) {
    var sel = context.document.getSelection();
    context.load(sel, 'text');
    return context.sync().then(function () {
      var text = sel.text ? sel.text.trim() : '';
      var el = document.getElementById('whitelist-text-preview');
      if (text) { el.textContent = text.length > 38 ? text.substring(0,38)+'…' : text; el.classList.remove('empty'); }
      else { el.textContent = '（未选中文字）'; el.classList.add('empty'); }
    });
  }).catch(function () {});
}

function doAddWhitelist() {
  // 优先使用文字输入框；输入框为空时再从 Word 选区读取
  var inputText = document.getElementById('whitelist-text-input').value.trim();
  if (inputText) {
    _applyAddWhitelist(inputText);
    document.getElementById('whitelist-text-input').value = '';
    return;
  }
  Word.run(function (context) {
    var sel = context.document.getSelection();
    context.load(sel, 'text');
    return context.sync().then(function () {
      var text = sel.text ? sel.text.trim() : '';
      if (!text) { showStatus('whitelist-status', '⚠️ 请先在 Word 中选中文字，或在输入框中直接输入', 'warning'); return; }
      _applyAddWhitelist(text);
      var el = document.getElementById('whitelist-text-preview');
      el.textContent = '（未选中文字）'; el.classList.add('empty');
    });
  }).catch(function (err) { showStatus('whitelist-status', '❌ ' + err.message, 'error'); });
}

function _applyAddWhitelist(text) {
  MappingTable.addToWhitelist(text);
  var existing = MappingTable.getAll().find(function (i) { return i.original === text; });
  if (existing) MappingTable.removeById(existing.id);
  MappingTable.forget(text);
  showStatus('whitelist-status', '✅ "' + text + '" 已加入白名单，识别时将跳过', 'success');
  renderWhitelistUI();
  renderList(); updateStatBar();
}

function renderWhitelistUI() {
  var items = MappingTable.getWhitelist();
  var el = document.getElementById('whitelist-list');
  if (items.length === 0) { el.innerHTML = '<div class="empty-hint">' + I18n.t('whitelist.empty') + '</div>'; return; }
  var html = '';
  items.forEach(function (kw) {
    html += '<div class="item-row">' +
      '<span class="item-badge" style="background:#585b70">' + I18n.t('whitelist.ignore') + '</span>' +
      '<span class="item-original">' + escapeHtml(kw) + '</span>' +
      '<button class="item-delete wl-del" data-kw="' + escapeAttr(kw) + '" title="×">×</button>' +
      '</div>';
  });
  el.innerHTML = html;
  el.querySelectorAll('.wl-del').forEach(function (btn) {
    btn.addEventListener('click', function () {
      MappingTable.removeFromWhitelist(btn.getAttribute('data-kw'));
      renderWhitelistUI();
      showStatus('whitelist-status', '✅ 已从白名单移除', 'success');
    });
  });
}

/* ============================================================
   AI 模式：Ollama
   ============================================================ */

function _runOllamaPhase(text, btn, totalAdded, countMap, report) {
  var modelName = document.getElementById('ollama-model-input').value.trim() || 'qwen2.5:7b';
  var totalSegs = Math.ceil(text.length / 1500);
  showStatus('scan-status', '④ Ollama 分析中... 第 1 / ' + totalSegs + ' 段', 'info');

  OllamaNER.recognize(text, modelName, function (cur, total) {
    showStatus('scan-status', '④ Ollama 分析中... 第 ' + cur + ' / ' + total + ' 段', 'info');
  }).then(function (entities) {
    var aiAdded = 0;
    entities.forEach(function (ent) {
      if (MappingTable.isWhitelisted(ent.original)) return;
      if (Redactor.isLegalStopword(ent.original)) return;
      if (_isSpuriousEntity(ent.original, ent.category)) return;
      var isNew = !MappingTable.getAll().find(function (i) { return i.original === ent.original; });
      if (isNew) {
        MappingTable.add(ent.original, ent.category, 'ollama');
        aiAdded++;
        var c = countOccurrences(text, ent.original);
        if (c > 0) countMap[ent.original] = c;
      }
    });
    window._hitCounts = countMap;
    totalAdded += aiAdded;
    report.push('Ollama（' + modelName + '）：发现 ' + entities.length + ' 个实体，新增 ' + aiAdded + ' 条');
    renderList(); updateStatBar();
    _finishScan(btn, totalAdded, report);
  }).catch(function (err) {
    report.push('Ollama 识别：出错（' + err.message + '），已跳过');
    _finishScan(btn, totalAdded, report);
  });
}

/** 检测 Ollama 连接状态（点击"检测"按钮触发） */
function doCheckOllama() {
  var modelName = document.getElementById('ollama-model-input').value.trim() || 'qwen2.5:7b';
  var btn = document.getElementById('btn-check-ollama');
  btn.disabled = true; btn.textContent = '…';
  showStatus('ollama-status-indicator', '检测中...', 'info');

  OllamaNER.checkStatus(modelName).then(function (result) {
    btn.disabled = false; btn.textContent = I18n.t('ollama.check.btn');
    showStatus('ollama-status-indicator', result.message, result.ok ? 'success' : 'error');
  });
}

/** 读取当前 AI 模式 */
function getAIMode() {
  var radio = document.querySelector('input[name="ai-mode"]:checked');
  return radio ? radio.value : 'bert';
}

/** 初始化 AI 模式（从 localStorage 恢复） */
function _initAIMode() {
  var saved = localStorage.getItem('word_redactor_ai_mode') || 'bert';
  var radio = document.getElementById('ai-mode-' + saved);
  if (radio) {
    radio.checked = true;
    if (saved === 'ollama') {
      document.getElementById('ollama-config').classList.remove('hidden');
    }
  } else {
    // 默认 BERT
    var bertRadio = document.getElementById('ai-mode-bert');
    if (bertRadio) bertRadio.checked = true;
  }
  // 恢复上次使用的模型名称
  var savedModel = localStorage.getItem('word_redactor_ollama_model');
  if (savedModel) {
    var modelInput = document.getElementById('ollama-model-input');
    if (modelInput) modelInput.value = savedModel;
  }
}

/* ============================================================
   步骤2：补充脱密
   ============================================================ */

function doAddSupplement() {
  var text = document.getElementById('supplement-text-input').value.trim();
  if (!text) { showStatus('supplement-status', '⚠️ 请输入要补充脱密的文字', 'warning'); return; }
  if (!window._supplementItems) window._supplementItems = [];
  var alreadyIn = window._supplementItems.find(function (i) { return i.text === text; });
  if (alreadyIn) { showStatus('supplement-status', '⚠️ "' + text + '" 已在补充列表中', 'warning'); return; }
  // 如果已在主映射表，也提示
  var inMain = MappingTable.getAll().find(function (i) { return i.original === text; });
  if (inMain) { showStatus('supplement-status', '⚠️ "' + text + '" 已在映射表中（' + inMain.placeholder + '）', 'warning'); return; }
  var category = document.getElementById('supplement-category-select').value;
  window._supplementItems.push({ text: text, category: category });
  document.getElementById('supplement-text-input').value = '';
  renderSupplementList();
  showStatus('supplement-status', '✅ 已加入补充列表，继续添加或点击"批量应用"', 'success');
}

function renderSupplementList() {
  var items = window._supplementItems || [];
  var el = document.getElementById('supplement-list');
  var applyBtn = document.getElementById('btn-apply-supplement');
  if (items.length === 0) {
    el.innerHTML = '<div class="empty-hint">' + I18n.t('supplement.empty') + '</div>';
    applyBtn.classList.add('hidden'); return;
  }
  applyBtn.classList.remove('hidden');
  var html = '';
  items.forEach(function (item, idx) {
    var cfg = Redactor.getCategoryConfig(item.category);
    html += '<div class="item-row">' +
      '<span class="item-badge" style="background:' + cfg.color + '">' + cfg.label + '</span>' +
      '<span class="item-original">' + escapeHtml(item.text) + '</span>' +
      '<button class="item-delete supp-del" data-idx="' + idx + '">×</button></div>';
  });
  el.innerHTML = html;
  el.querySelectorAll('.supp-del').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var idx = parseInt(btn.getAttribute('data-idx'));
      window._supplementItems.splice(idx, 1);
      renderSupplementList();
      if ((window._supplementItems || []).length === 0) hideStatus('supplement-status');
    });
  });
}

function doApplySupplement() {
  var items = window._supplementItems || [];
  if (items.length === 0) { showStatus('supplement-status', '⚠️ 补充列表为空', 'warning'); return; }

  var btn = document.getElementById('btn-apply-supplement');
  btn.disabled = true;
  showStatus('supplement-status', '正在应用补充脱密...', 'info');

  // 先加入映射表，生成占位符
  var addedItems = [];
  items.forEach(function (item) {
    var ph = MappingTable.add(item.text, item.category, 'supplement');
    MappingTable.remember(item.text, item.category);
    addedItems.push({ text: item.text, category: item.category, placeholder: ph });
  });

  // 按长度降序排列，避免短词被先替换导致长词匹配失败
  var sortedItems = addedItems.slice().sort(function (a, b) { return b.text.length - a.text.length; });

  Word.run(function (context) {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    var searches = sortedItems.map(function (item) {
      var results = context.document.body.search(item.text, { matchCase: true });
      context.load(results, 'items');
      return { item: item, results: results };
    });
    return context.sync().then(function () {
      var total = 0;
      var details = [];
      searches.forEach(function (s) {
        var cnt = s.results.items.length;
        total += cnt;
        s.results.items.forEach(function (range) {
          range.insertText(s.item.placeholder, Word.InsertLocation.replace);
        });
        details.push(s.item.text + ' → ' + s.item.placeholder + '（' + cnt + '处）');
      });
      return context.sync().then(function () {
        btn.disabled = false;
        window._supplementItems = [];
        renderSupplementList();
        renderList(); updateStatBar();
        if (total === 0) {
          showStatus('supplement-status', '⚠️ 文档中未找到这些词，已加入映射表备用。\n' + details.join('\n'), 'warning');
        } else {
          showStatus('supplement-status', '✅ 补充脱密完成！共替换 ' + total + ' 处。\n' + details.join('\n') + '\n\n请在"审阅"菜单确认修订。', 'success');
        }
      });
    });
  }).catch(function (err) {
    showStatus('supplement-status', '❌ ' + err.message, 'error');
    btn.disabled = false;
  });
}

/* ============================================================
   类别修改下拉菜单
   ============================================================ */

function showCatDropdown(badgeEl, itemId) {
  // 移除已有的下拉菜单
  var existing = document.getElementById('cat-dropdown');
  if (existing) { existing.remove(); return; } // 再次点击同一徽章时关闭

  var dropdown = document.createElement('div');
  dropdown.id = 'cat-dropdown';
  dropdown.className = 'cat-dropdown';

  Redactor.getAllCategories().forEach(function (cat) {
    var cfg = Redactor.getCategoryConfig(cat.key);
    var opt = document.createElement('div');
    opt.className = 'cat-dropdown-item';
    opt.innerHTML =
      '<span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:' + cfg.color + ';flex-shrink:0"></span>' +
      escapeHtml(cat.label);
    opt.addEventListener('click', function (e) {
      e.stopPropagation();
      MappingTable.updateCategory(itemId, cat.key);
      dropdown.remove();
      renderList(); updateStatBar();
    });
    dropdown.appendChild(opt);
  });

  // 定位到徽章下方
  var rect = badgeEl.getBoundingClientRect();
  dropdown.style.top = (rect.bottom + 3) + 'px';
  dropdown.style.left = rect.left + 'px';
  document.body.appendChild(dropdown);

  // 点击外部关闭
  setTimeout(function () {
    document.addEventListener('click', function closeDrop() {
      dropdown.remove();
      document.removeEventListener('click', closeDrop);
    }, { once: true });
  }, 10);
}

/**
 * 点击列表项 → 在文档中定位该词
 * 多次点击同一条目时，依次循环跳转到每一处出现位置
 */
function doJumpToItem(rowEl, original) {
  if (!original) return;
  if (!window._jumpCounters) window._jumpCounters = {};

  Word.run(function (context) {
    // 优先区分大小写搜索；失败时降级为不区分
    var results = context.document.body.search(original, { matchCase: true });
    context.load(results, 'items');
    return context.sync().then(function () {
      var items = results.items;

      // 如果区分大小写找不到，尝试不区分大小写（处理修订后大小写变化）
      if (items.length === 0) {
        var results2 = context.document.body.search(original, { matchCase: false });
        context.load(results2, 'items');
        return context.sync().then(function () {
          if (results2.items.length === 0) {
            showStatus('scan-status',
              '⚠️ ' + I18n.t('jump.notfound') + '：' + original +
              '\n（可能已被替换为占位符，或位于表格/页眉中）', 'warning');
            return;
          }
          _selectOccurrence(context, rowEl, original, results2.items);
          return context.sync();
        });
      }

      _selectOccurrence(context, rowEl, original, items);
      return context.sync();
    });
  }).catch(function () { /* 静默失败 */ });
}

/** 选中指定出现位置（循环），并更新状态栏 */
function _selectOccurrence(context, rowEl, original, items) {
  var total = items.length;
  var counter = window._jumpCounters[original] || 0;
  var idx = counter % total;
  window._jumpCounters[original] = idx + 1; // 下次点击跳下一处

  items[idx].select();

  var shortText = original.length > 15 ? original.substring(0, 15) + '…' : original;
  if (total > 1) {
    showStatus('scan-status',
      '📍 "' + shortText + '"（第 ' + (idx + 1) + ' 处 / 共 ' + total +
      ' 处，再次点击跳转下一处）', 'info');
  }
  if (rowEl) {
    rowEl.classList.add('jump-flash');
    setTimeout(function () { rowEl.classList.remove('jump-flash'); }, 700);
  }
}

/**
 * 判断 AI 返回的实体是否为"异常实体"，需过滤
 * 处理：职衔混入、文件编号、过长字符串（表格单元格拼接产物）
 */
function _isSpuriousEntity(text, category) {
  if (!text) return true;

  // 过长的"人名"（人名一般不超过 20 字符）
  if (category === 'person' && text.length > 20) return true;

  // 职衔词出现在实体文本中（说明是表格拼接产物）
  var titlePatterns = [
    /\bchief\s+executive\s+officer\b/i,
    /\bmanaging\s+director\b/i,
    /\bgeneral\s+manager\b/i,
    /\bexecutive\s+director\b/i,
    /\bauthorized\s+(signatory|representative)\b/i,
    /\blegal\s+representative\b/i,
    /\b(总经理|董事长|法定代表人|授权代表|签字人)\b/
  ];
  for (var i = 0; i < titlePatterns.length; i++) {
    if (titlePatterns[i].test(text)) return true;
  }

  return false;
}

function escapeHtml(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function escapeAttr(s) {
  return String(s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function countOccurrences(text, search) {
  var count = 0; var pos = 0;
  while ((pos = text.indexOf(search, pos)) !== -1) { count++; pos += search.length; }
  return count;
}
