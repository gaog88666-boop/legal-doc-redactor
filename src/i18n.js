/* =====================================================
   i18n.js — 中英文界面切换
   ===================================================== */

var I18n = (function () {

  var _lang = localStorage.getItem('word_redactor_lang') || 'zh';

  var STRINGS = {
    zh: {
      // 标题
      'app.title': '法律文件脱密工具',
      'app.subtitle': '纯本地运行 · 数据安全',

      // 步骤导航
      'step.1': '1.识别',
      'step.2': '2.脱密',
      'step.3': '3.导出',
      'step.4': '4.还原',

      // 步骤1
      'scan.title': '🔍 自动识别',
      'scan.hint': '一键完成：正则规则 + 记忆库 + AI 模型',
      'scan.btn': '自动识别敏感信息',
      'scan.ai.chk': '启用 AI 识别（首次需下载模型约 180MB）',

      // AI 模式选择
      'scan.ai.mode.label': 'AI 识别模式',
      'scan.ai.mode.none':  '关闭（仅正则 + 记忆库）',
      'scan.ai.mode.bert':  '本地 BERT（首次约 180MB，识别人名/公司）',
      'scan.ai.mode.ollama':'Ollama 大模型（人名/公司/地址，效果更好）',

      // Ollama 配置
      'ollama.check.btn':      '检测',
      'ollama.model.placeholder': '模型名称，如 qwen2.5:7b',
      'ollama.require.hint':   '需先启动 Ollama App 和本地服务器（node server.js）',

      'manual.title': '✏️ 手动标记',
      'manual.hint': '在 Word 中选中文字后，选择类别并点击"添加标记"；或直接在下方输入框中输入',
      'manual.placeholder': '（未选中文字）',
      'manual.input.placeholder': '或直接输入要标记的文字',
      'manual.btn.refresh': '↺',
      'manual.btn.add': '添加标记',

      'cat.person': '👤 人名',
      'cat.org': '🏢 公司/机构',
      'cat.amount': '💰 金额',
      'cat.date': '📅 日期',
      'cat.phone': '📞 电话号码',
      'cat.id': '🪪 证件号',
      'cat.address': '📍 地址',
      'cat.email': '📧 邮箱',
      'cat.other': '🔖 其他敏感信息',

      'list.title': '📋 已标记项目',
      'list.empty': '还没有标记项目。\n点击"自动识别"或手动标记文字。',
      'list.clear': '清空全部',
      'list.clear.confirm': '再点一次确认清空',

      // 按钮动态状态
      'scan.btn.running': '识别中...',
      'redline.btn.running': '生成中...',
      'redline.btn.done': '重新生成脱密文稿',
      'restore.in.doc.btn.running': '还原中...',

      // 统计栏
      'stat.total': '共',
      'stat.unit': '项',
      'stat.person': '人名',
      'stat.org': '公司',
      'stat.amount': '金额',
      'stat.date': '日期',
      'stat.phone': '电话',
      'stat.id': '证件号',
      'stat.address': '地址',
      'stat.email': '邮箱',
      'stat.other': '其他',

      // 跳转定位
      'jump.tooltip': '点击在文档中定位',
      'jump.notfound': '文档中未找到此文本',

      // 白名单空状态
      'whitelist.ignore': '忽略',

      'memory.title': '🧠 记忆库',
      'memory.hint': '手动标记过的词会自动记住，下次识别时自动匹配。点 × 可从记忆库删除。',
      'memory.empty': '记忆库为空',

      'whitelist.title': '🚫 白名单',
      'whitelist.hint': '加入白名单的词不会被识别为敏感信息。在 Word 中选中，或直接在下方输入。',
      'whitelist.placeholder': '（未选中文字）',
      'whitelist.input.placeholder': '或直接输入要加入白名单的词',
      'whitelist.btn.add': '加入白名单',
      'whitelist.empty': '白名单为空',

      'mapping.title': '💾 映射表',
      'mapping.export': '导出 JSON',
      'mapping.import': '导入 JSON',
      'mapping.import.confirm': '确认导入',
      'mapping.import.placeholder': '粘贴 JSON 内容后点击「确认导入」',

      // 补充脱密
      'supplement.title': '➕ 补充脱密',
      'supplement.hint': '脱密后发现遗漏？在此直接输入，批量添加后一键应用到文档。',
      'supplement.input.placeholder': '输入遗漏的敏感词',
      'supplement.btn.add': '加入补充列表',
      'supplement.btn.apply': '批量应用到文档（Redline）',
      'supplement.empty': '暂无补充项',
      'supplement.cat.change': '点击修改类别',

      // 步骤2
      'redline.pending.title': '📋 待替换项目',
      'redline.pending.empty': '请先在"1.识别"中完成标记。',
      'redline.title': '🔄 生成脱密文稿',
      'redline.hint': '点击后，Word 文档将进入修订模式（Redline）：原文被删除线划掉，占位符以插入标记显示。你可以逐条审阅。',
      'redline.btn': '生成脱密文稿（Redline）',
      'redline.tips.title': '💡 审阅提示',
      'redline.tip.1': '在 Word 中点击顶部 "审阅" 菜单可管理修订',
      'redline.tip.2': '右键单条修订可单独接受或拒绝',
      'redline.tip.3': '确认无误后，点击 "接受所有修订"，文档变为干净的脱密版本',
      'redline.tip.4': '完成后切到 "3.导出" 进行下一步操作',

      // 步骤3
      'export.doc.title': '📄 当前文档状态',
      'export.doc.hint': '接受修订后，当前文档本身就是脱密版本。你可以直接将整个文档发送给 AI。',
      'export.doc.preview': '预览当前文档全文',
      'export.prompt.title': '🤖 AI 防篡改提示词',
      'export.prompt.hint': '复制时自动附加在文本开头，防止 AI 翻译或改写占位符。可以编辑修改。',
      'export.copy.title': '📋 复制操作',
      'export.copy.with': '复制全文（含提示词）',
      'export.copy.without': '复制全文（不含提示词）',
      'export.save': '另存为新文档（脱密版）',

      // 步骤4
      'restore.method.title': '🔁 还原方式',
      'restore.method.hint': '将文档中的占位符替换回真实内容。有两种方式：',
      'restore.in.doc.title': '方式一：直接在文档中还原（推荐）',
      'restore.in.doc.hint': '搜索当前文档中的所有占位符，以修订模式替换为真实内容。适合长文档。',
      'restore.in.doc.btn': '在文档中还原占位符',
      'restore.text.title': '方式二：粘贴文本还原',
      'restore.text.hint': '将 AI 处理后的文本粘贴到下方，还原后复制结果。适合在其他地方使用。',
      'restore.text.placeholder': '在此粘贴 AI 的回复内容...',
      'restore.text.btn': '还原文本中的占位符',
      'restore.result.title': '✅ 还原结果（文本模式）',
      'restore.copy': '复制结果',
    },

    en: {
      // Header
      'app.title': 'Legal Doc Redactor',
      'app.subtitle': 'Local only · Data secure',

      // Steps
      'step.1': '1.Detect',
      'step.2': '2.Redact',
      'step.3': '3.Export',
      'step.4': '4.Restore',

      // Step 1
      'scan.title': '🔍 Auto Detect',
      'scan.hint': 'One click: regex rules + memory + AI model',
      'scan.btn': 'Auto Detect Sensitive Info',
      'scan.ai.chk': 'Enable AI detection (first run ~180MB download)',

      // AI mode
      'scan.ai.mode.label': 'AI Detection Mode',
      'scan.ai.mode.none':  'Off (regex + memory only)',
      'scan.ai.mode.bert':  'Local BERT (first run ~180MB, names/orgs)',
      'scan.ai.mode.ollama':'Ollama LLM (names/orgs/addresses, better accuracy)',

      // Ollama config
      'ollama.check.btn':         'Test',
      'ollama.model.placeholder': 'Model name, e.g. qwen2.5:7b',
      'ollama.require.hint':      'Requires Ollama App + local server (node server.js)',

      'manual.title': '✏️ Manual Mark',
      'manual.hint': 'Select text in Word, or type directly below, then click "Add Mark"',
      'manual.placeholder': '(no text selected)',
      'manual.input.placeholder': 'Or type text to mark directly',
      'manual.btn.refresh': '↺',
      'manual.btn.add': 'Add Mark',

      'cat.person': '👤 Person',
      'cat.org': '🏢 Company/Org',
      'cat.amount': '💰 Amount',
      'cat.date': '📅 Date',
      'cat.phone': '📞 Phone',
      'cat.id': '🪪 ID Number',
      'cat.address': '📍 Address',
      'cat.email': '📧 Email',
      'cat.other': '🔖 Other',

      'list.title': '📋 Marked Items',
      'list.empty': 'No items yet.\nClick "Auto Detect" or mark text manually.',
      'list.clear': 'Clear All',
      'list.clear.confirm': 'Click again to confirm',

      'memory.title': '🧠 Memory',
      'memory.hint': 'Manually marked words are remembered and auto-matched next time. Click × to remove.',
      'memory.empty': 'Memory is empty',

      'whitelist.title': '🚫 Whitelist',
      'whitelist.hint': 'Whitelisted words will not be detected. Select text in Word, or type directly below.',
      'whitelist.placeholder': '(no text selected)',
      'whitelist.input.placeholder': 'Or type a word to whitelist directly',
      'whitelist.btn.add': 'Add to Whitelist',
      'whitelist.empty': 'Whitelist is empty',

      'mapping.title': '💾 Mapping Table',
      'mapping.export': 'Export JSON',
      'mapping.import': 'Import JSON',
      'mapping.import.confirm': 'Confirm Import',
      'mapping.import.placeholder': 'Paste JSON content then click "Confirm Import"',

      // Supplement
      'supplement.title': '➕ Supplement Redaction',
      'supplement.hint': 'Missed something? Add items here and apply to document in one click.',
      'supplement.input.placeholder': 'Type missed sensitive text',
      'supplement.btn.add': 'Add to Supplement List',
      'supplement.btn.apply': 'Apply to Document (Redline)',
      'supplement.empty': 'No supplement items yet',
      'supplement.cat.change': 'Click to change category',

      // Step 2
      'redline.pending.title': '📋 Items to Replace',
      'redline.pending.empty': 'Please complete detection in "1.Detect" first.',
      'redline.title': '🔄 Generate Redline',
      'redline.hint': 'Word will enter Track Changes mode: original text struck through, placeholders inserted.',
      'redline.btn': 'Generate Redline Draft',
      'redline.tips.title': '💡 Review Tips',
      'redline.tip.1': 'Click "Review" menu in Word to manage tracked changes',
      'redline.tip.2': 'Right-click a change to accept or reject individually',
      'redline.tip.3': 'Click "Accept All Changes" to get a clean redacted document',
      'redline.tip.4': 'Then switch to "3.Export" for next steps',

      // Step 3
      'export.doc.title': '📄 Document Status',
      'export.doc.hint': 'After accepting revisions, the current document is the redacted version. You can send the whole document to AI.',
      'export.doc.preview': 'Preview Full Document',
      'export.prompt.title': '🤖 AI Safety Prompt',
      'export.prompt.hint': 'Auto-prepended when copying, prevents AI from translating or rewriting placeholders.',
      'export.copy.title': '📋 Copy',
      'export.copy.with': 'Copy Full Text (with prompt)',
      'export.copy.without': 'Copy Full Text (without prompt)',
      'export.save': 'Save as New Doc (redacted)',

      // Step 4
      'restore.method.title': '🔁 Restore Method',
      'restore.method.hint': 'Replace placeholders back with real content. Two methods available:',
      'restore.in.doc.title': 'Method 1: Restore in Document (Recommended)',
      'restore.in.doc.hint': 'Searches the current document for placeholders and replaces them using Track Changes. Best for long docs.',
      'restore.in.doc.btn': 'Restore in Document',
      'restore.text.title': 'Method 2: Paste Text Restore',
      'restore.text.hint': 'Paste AI-processed text below to restore. Best for use elsewhere.',
      'restore.text.placeholder': 'Paste AI response here...',
      'restore.text.btn': 'Restore Placeholders in Text',
      'restore.result.title': '✅ Restore Result (text mode)',
      'restore.copy': 'Copy Result',

      // Button dynamic states
      'scan.btn.running': 'Detecting...',
      'redline.btn.running': 'Generating...',
      'redline.btn.done': 'Re-generate Redline',
      'restore.in.doc.btn.running': 'Restoring...',

      // Stat bar
      'stat.total': 'Total',
      'stat.unit': 'items',
      'stat.person': 'Person',
      'stat.org': 'Org',
      'stat.amount': 'Amount',
      'stat.date': 'Date',
      'stat.phone': 'Phone',
      'stat.id': 'ID',
      'stat.address': 'Addr',
      'stat.email': 'Email',
      'stat.other': 'Other',

      // Jump to location
      'jump.tooltip': 'Click to locate in document',
      'jump.notfound': 'Text not found in document',

      // Whitelist
      'whitelist.ignore': 'Ignore',
    }
  };

  function t(key) {
    return (STRINGS[_lang] && STRINGS[_lang][key]) || (STRINGS['zh'][key]) || key;
  }

  function getLang() { return _lang; }

  function toggle() {
    _lang = _lang === 'zh' ? 'en' : 'zh';
    localStorage.setItem('word_redactor_lang', _lang);
    applyAll();
    return _lang;
  }

  function applyAll() {
    document.querySelectorAll('[data-i18n]').forEach(function (el) {
      var key = el.getAttribute('data-i18n');
      var val = t(key);
      if (el.tagName === 'INPUT' && el.type !== 'checkbox') {
        el.placeholder = val;
      } else if (el.tagName === 'TEXTAREA') {
        el.placeholder = val;
      } else {
        // 保留子元素，只替换文本节点
        var hasChildren = el.children.length > 0;
        if (!hasChildren) { el.textContent = val; }
        else {
          // 只替换第一个文本节点
          for (var i = 0; i < el.childNodes.length; i++) {
            if (el.childNodes[i].nodeType === 3) {
              el.childNodes[i].textContent = val; break;
            }
          }
        }
      }
    });
    // 更新语言切换按钮
    var btn = document.getElementById('btn-lang');
    if (btn) btn.textContent = _lang === 'zh' ? 'EN' : '中';
  }

  return { t: t, getLang: getLang, toggle: toggle, applyAll: applyAll };
})();
