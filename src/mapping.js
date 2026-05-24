/* =====================================================
   mapping.js — 映射表管理
   负责：存储占位符↔原文的对应关系，支持导出/导入 JSON
   ===================================================== */

var MappingTable = (function () {

  // 内存中的映射条目列表
  // 每条：{ id, placeholder, original, category, source }
  var _items = [];
  var _nextId = 1;
  var STORAGE_KEY   = 'word_redactor_mapping';
  var MEMORY_KEY    = 'word_redactor_memory';    // 识别记忆库
  var WHITELIST_KEY = 'word_redactor_whitelist'; // 白名单

  /**
   * 自动保存到 localStorage
   */
  function _save() {
    try {
      var data = { version: '1.0', nextId: _nextId, items: _items };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    } catch (e) { /* localStorage 不可用时静默失败 */ }
  }

  /**
   * 从 localStorage 恢复
   * @returns {boolean} 是否有数据被恢复
   */
  function load() {
    try {
      var raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return false;
      var data = JSON.parse(raw);
      if (data.items && data.items.length > 0) {
        _items = data.items;
        _nextId = data.nextId || (_items.length + 1);
        return true;
      }
    } catch (e) { /* 解析失败时忽略 */ }
    return false;
  }

  /**
   * 添加一条记录
   * 如果该原文已存在，直接返回已有的占位符（不重复添加）
   * @param {string} original  原始文本
   * @param {string} category  类别
   * @param {string} source    来源：'auto' 或 'manual'
   * @returns {string} 占位符
   */
  function add(original, category, source) {
    // 检查是否已有相同原文
    var existing = _items.find(function (item) {
      return item.original === original;
    });
    if (existing) return existing.placeholder;

    // 生成新占位符
    var placeholder = Redactor.generatePlaceholder(category, _items);

    _items.push({
      id: _nextId++,
      placeholder: placeholder,
      original: original,
      category: category,
      source: source || 'manual'
    });

    _save();
    return placeholder;
  }

  /**
   * 根据 id 修改类别（保持占位符不变）
   * @param {number} id
   * @param {string} newCategory
   */
  function updateCategory(id, newCategory) {
    var item = _items.find(function (i) { return i.id === id; });
    if (item) { item.category = newCategory; _save(); }
  }

  /**
   * 根据 id 删除一条记录
   */
  function removeById(id) {
    _items = _items.filter(function (item) { return item.id !== id; });
    _save();
  }

  /**
   * 根据占位符查找原文
   * @param {string} placeholder
   * @returns {string|null}
   */
  function getOriginal(placeholder) {
    var item = _items.find(function (i) { return i.placeholder === placeholder; });
    return item ? item.original : null;
  }

  /**
   * 获取所有条目（返回副本）
   */
  function getAll() {
    return _items.slice();
  }

  /**
   * 获取统计信息
   */
  function getStats() {
    var stats = {};
    _items.forEach(function (item) {
      stats[item.category] = (stats[item.category] || 0) + 1;
    });
    return stats;
  }

  /**
   * 清空所有条目
   */
  function clear() {
    _items = [];
    _nextId = 1;
    _save();
  }

  /**
   * 导出为 JSON 字符串
   */
  function exportJSON() {
    var data = {
      version: '1.0',
      exportTime: new Date().toISOString(),
      items: _items
    };
    return JSON.stringify(data, null, 2);
  }

  /**
   * 从 JSON 字符串导入（追加到现有映射表）
   * @param {string} jsonStr
   * @returns {number} 成功导入的条目数
   */
  function importJSON(jsonStr) {
    var data = JSON.parse(jsonStr);
    var imported = 0;
    var items = data.items || data; // 兼容直接传数组

    items.forEach(function (item) {
      if (item.placeholder && item.original && item.category) {
        // 检查占位符是否已存在
        var exists = _items.find(function (i) { return i.placeholder === item.placeholder; });
        if (!exists) {
          _items.push({
            id: _nextId++,
            placeholder: item.placeholder,
            original: item.original,
            category: item.category,
            source: item.source || 'imported'
          });
          imported++;
        }
      }
    });
    if (imported > 0) _save();
    return imported;
  }

  /**
   * 将文本中的占位符全部还原为原文
   * @param {string} text  含占位符的文本
   * @returns {{ result: string, unresolved: string[], autoFixed: string[] }}
   */
  function restoreText(text) {
    var result = text;
    var unresolved = [];
    var autoFixed = [];

    // 构建占位符→原文映射（含英文变体的智能匹配）
    var placeholderMap = {};
    _items.forEach(function (item) {
      placeholderMap[item.placeholder] = item.original;
    });

    // 第一步：直接替换已知占位符
    Object.keys(placeholderMap).forEach(function (placeholder) {
      result = result.split(placeholder).join(placeholderMap[placeholder]);
    });

    // 第二步：检查残留的 [...] 格式
    var remaining = result.match(/\[[^\]]{1,30}\]/g) || [];
    remaining.forEach(function (token) {
      // 尝试智能匹配：把英文变体映射回中文占位符
      var fixed = tryAutoFix(token, placeholderMap);
      if (fixed) {
        result = result.split(token).join(fixed);
        autoFixed.push(token + ' → ' + fixed);
      } else {
        unresolved.push(token);
      }
    });

    return { result: result, unresolved: unresolved, autoFixed: autoFixed };
  }

  /**
   * 尝试自动修复被 AI 翻译的占位符
   * 例如：[Party A Personnel A] → [甲方人员A]（如果映射表中有对应项）
   * 这里做简化版：按字母序号匹配
   */
  function tryAutoFix(token, placeholderMap) {
    // 提取末尾字母/数字
    var m = token.match(/([A-Z]+\d*)\]$/);
    if (!m) return null;
    var suffix = m[1];

    // 在所有占位符中找相同后缀的
    var candidates = Object.keys(placeholderMap).filter(function (p) {
      return p.endsWith(suffix + ']');
    });
    if (candidates.length === 1) return placeholderMap[candidates[0]];
    return null;
  }

  /* =====================================================
     识别记忆库
     记住用户手动标记过的关键词，下次自动识别
     格式：[{ keyword, category }]
     ===================================================== */

  function _loadMemory() {
    try {
      var raw = localStorage.getItem(MEMORY_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch (e) { return []; }
  }

  function _saveMemory(list) {
    try { localStorage.setItem(MEMORY_KEY, JSON.stringify(list)); } catch (e) {}
  }

  /**
   * 将一条记录加入记忆库
   */
  function remember(keyword, category) {
    var list = _loadMemory();
    var exists = list.find(function (m) { return m.keyword === keyword; });
    if (!exists) {
      list.push({ keyword: keyword, category: category });
      _saveMemory(list);
    }
  }

  /**
   * 从记忆库删除一条
   */
  function forget(keyword) {
    var list = _loadMemory();
    list = list.filter(function (m) { return m.keyword !== keyword; });
    _saveMemory(list);
  }

  /**
   * 在文本中搜索记忆库中的所有关键词
   * @param {string} text
   * @returns {Array} [{category, original, index, endIndex}]
   */
  function scanMemory(text) {
    var list = _loadMemory();
    var results = [];
    list.forEach(function (m) {
      var pos = 0;
      while ((pos = text.indexOf(m.keyword, pos)) !== -1) {
        results.push({
          category: m.category,
          original: m.keyword,
          index: pos,
          endIndex: pos + m.keyword.length
        });
        pos += m.keyword.length;
      }
    });
    return results;
  }

  /**
   * 获取记忆库所有条目
   */
  function getMemoryList() {
    return _loadMemory();
  }

  /**
   * 清空记忆库
   */
  function clearMemory() {
    _saveMemory([]);
  }

  /* =====================================================
     白名单：加入后不会被识别为敏感信息
     ===================================================== */

  function _loadWhitelist() {
    try {
      var raw = localStorage.getItem(WHITELIST_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch (e) { return []; }
  }

  function _saveWhitelist(list) {
    try { localStorage.setItem(WHITELIST_KEY, JSON.stringify(list)); } catch (e) {}
  }

  function addToWhitelist(keyword) {
    var list = _loadWhitelist();
    if (!list.includes(keyword)) {
      list.push(keyword);
      _saveWhitelist(list);
    }
  }

  function removeFromWhitelist(keyword) {
    var list = _loadWhitelist().filter(function (w) { return w !== keyword; });
    _saveWhitelist(list);
  }

  function getWhitelist() {
    return _loadWhitelist();
  }

  function isWhitelisted(keyword) {
    return _loadWhitelist().includes(keyword);
  }

  function clearWhitelist() {
    _saveWhitelist([]);
  }

  /* =====================================================
     子集去重
     扫描完成后，移除被更长实体完全包含的短实体
     （仅当短实体在原文中无独立出现时才移除）
     ===================================================== */

  /**
   * 检查 shorter 是否在 text 中有独立出现（不被 longer 覆盖的位置）
   * @returns {number} 独立出现次数（找到 1 次即停止）
   */
  function _countStandalone(text, shorter, longer) {
    var pos = 0;
    while ((pos = text.indexOf(shorter, pos)) !== -1) {
      var isWithin = false;
      var p2 = 0;
      while ((p2 = text.indexOf(longer, p2)) !== -1) {
        if (pos >= p2 && (pos + shorter.length) <= (p2 + longer.length)) {
          isWithin = true;
          break;
        }
        p2++;
      }
      if (!isWithin) return 1; // 找到一处独立出现，不需要继续
      pos++;
    }
    return 0;
  }

  /**
   * 去除被更长实体包含的冗余子实体
   * 例："建设银行" 和 "中国建设银行股份有限公司深圳分行" 同时存在，
   * 且"建设银行"在文中从不独立出现时，移除"建设银行"
   * @param {string} text  原始文档文本
   * @returns {number} 移除的条目数
   */
  function removeSubsumedEntities(text) {
    if (!text || _items.length < 2) return 0;

    // 按原文长度降序排列，长的在前
    var sorted = _items.slice().sort(function (a, b) {
      return b.original.length - a.original.length;
    });

    var toRemove = {};

    for (var i = 0; i < sorted.length; i++) {
      if (toRemove[sorted[i].id]) continue;
      var longer = sorted[i].original;

      for (var j = i + 1; j < sorted.length; j++) {
        if (toRemove[sorted[j].id]) continue;
        var shorter = sorted[j].original;

        // 必须是真子串（长度不同）
        if (shorter === longer) continue;
        if (longer.indexOf(shorter) === -1) continue;

        // 如果 shorter 在文中有独立出现，则保留
        if (_countStandalone(text, shorter, longer) === 0) {
          toRemove[sorted[j].id] = true;
        }
      }
    }

    var removeCount = Object.keys(toRemove).length;
    if (removeCount > 0) {
      _items = _items.filter(function (item) { return !toRemove[item.id]; });
      _save();
    }
    return removeCount;
  }

  return {
    add: add,
    removeById: removeById,
    updateCategory: updateCategory,
    getOriginal: getOriginal,
    getAll: getAll,
    getStats: getStats,
    clear: clear,
    load: load,
    exportJSON: exportJSON,
    importJSON: importJSON,
    restoreText: restoreText,
    remember: remember,
    forget: forget,
    scanMemory: scanMemory,
    getMemoryList: getMemoryList,
    clearMemory: clearMemory,
    removeSubsumedEntities: removeSubsumedEntities,
    addToWhitelist: addToWhitelist,
    removeFromWhitelist: removeFromWhitelist,
    getWhitelist: getWhitelist,
    isWhitelisted: isWhitelisted,
    clearWhitelist: clearWhitelist
  };

})();
