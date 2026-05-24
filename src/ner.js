/* =====================================================
   ner.js — 本地 AI 命名实体识别
   使用 Transformers.js 在浏览器端运行 NER 模型
   识别：人名(PER)、公司/机构(ORG)、地址(LOC)
   ===================================================== */

var NER = (function () {

  var _pipeline = null;
  var _loading = false;
  var _ready = false;
  var _error = null;

  // 模型配置
  var MODEL_NAME = 'Xenova/bert-base-multilingual-cased-ner-hrl';
  var SOURCES = [
    'https://huggingface.co',   // 官方源
    'https://hf-mirror.com'     // 国内镜像
  ];

  // NER 标签 → 插件类别映射
  var LABEL_MAP = {
    'PER': 'person',
    'LOC': 'address',
    'ORG': 'org'
  };

  /**
   * 加载 NER 模型
   * @param {function} onProgress - 进度回调 function(msg)
   * @returns {Promise<boolean>}
   */
  async function load(onProgress) {
    if (_ready) return true;
    if (_loading) return false;
    _loading = true;
    _error = null;

    onProgress && onProgress('正在加载 AI 模型库...');

    // 动态加载 Transformers.js
    try {
      if (typeof window.TransformersApi === 'undefined') {
        await loadScript('https://cdn.jsdelivr.net/npm/@huggingface/transformers@3');
      }
    } catch (e) {
      _error = 'Transformers.js 库加载失败';
      _loading = false;
      return false;
    }

    var transformers = window.TransformersApi || window.Transformers;
    if (!transformers && typeof pipeline !== 'undefined') {
      // Transformers.js v3 exports to global scope
      transformers = { pipeline: pipeline, env: env };
    }

    if (!transformers) {
      _error = 'Transformers.js 库未正确加载';
      _loading = false;
      return false;
    }

    // 尝试从不同源加载模型
    for (var i = 0; i < SOURCES.length; i++) {
      var source = SOURCES[i];
      onProgress && onProgress('正在下载 AI 模型（源' + (i + 1) + '/' + SOURCES.length + '）...\n首次约需 1-2 分钟，之后有缓存');

      try {
        if (transformers.env) {
          transformers.env.remoteHost = source;
          transformers.env.allowLocalModels = false;
        }

        _pipeline = await transformers.pipeline('token-classification', MODEL_NAME, {
          progress_callback: function (p) {
            if (p.status === 'progress' && p.total) {
              var pct = Math.round((p.loaded / p.total) * 100);
              onProgress && onProgress('下载模型中... ' + pct + '%');
            }
          }
        });

        _ready = true;
        _loading = false;
        onProgress && onProgress('AI 模型加载完成');
        return true;

      } catch (e) {
        console.warn('从 ' + source + ' 加载模型失败:', e);
        continue;
      }
    }

    _error = '所有下载源均失败，AI 识别不可用';
    _loading = false;
    return false;
  }

  /**
   * 对文本进行命名实体识别
   * @param {string} text
   * @param {function} onProgress - 进度回调 function(current, total)
   * @returns {Promise<Array>} [{category, original, index, endIndex}]
   */
  async function recognize(text, onProgress) {
    if (!_ready || !_pipeline) return [];

    // 大文档分段处理（每段不超过 450 字符，按句号/换行分段）
    var segments = splitText(text, 450);
    var total = segments.length;
    var allEntities = [];

    for (var i = 0; i < segments.length; i++) {
      var seg = segments[i];
      onProgress && onProgress(i + 1, total);
      try {
        var results = await _pipeline(seg.text, { ignore_labels: [] });
        var merged = mergeEntities(results);

        merged.forEach(function (ent) {
          var category = LABEL_MAP[ent.entity_group || ent.entity];
          if (!category) return;
          // 过滤掉太短或置信度太低的结果
          if (ent.word.length < 2) return;
          if (ent.score < 0.6) return;

          allEntities.push({
            category: category,
            original: ent.word.trim(),
            index: seg.offset + (ent.start || 0),
            endIndex: seg.offset + (ent.end || ent.start + ent.word.length)
          });
        });
      } catch (e) {
        console.warn('NER 处理第 ' + (i + 1) + ' 段失败:', e);
      }
    }

    // 去重（相同原文只保留一个）
    var seen = {};
    return allEntities.filter(function (ent) {
      if (seen[ent.original]) return false;
      seen[ent.original] = true;
      return true;
    });
  }

  /**
   * 合并 BIO 标签的实体（B-PER, I-PER → 一个完整人名）
   */
  function mergeEntities(results) {
    if (!results || results.length === 0) return [];
    var merged = [];
    var current = null;

    results.forEach(function (token) {
      var label = token.entity || token.entity_group || '';
      var isBegin = label.startsWith('B-');
      var isInside = label.startsWith('I-');
      var entityType = label.replace(/^[BI]-/, '');

      if (isBegin || (!isInside && entityType !== 'O')) {
        if (current) merged.push(current);
        current = {
          entity_group: entityType,
          word: token.word || '',
          score: token.score || 0,
          start: token.start,
          end: token.end
        };
      } else if (isInside && current && entityType === current.entity_group) {
        // 拼接到当前实体
        var w = (token.word || '').replace(/^##/, '');
        current.word += w;
        current.end = token.end;
        current.score = Math.min(current.score, token.score);
      } else {
        if (current) merged.push(current);
        current = null;
      }
    });
    if (current) merged.push(current);

    // 清理 ## 等 tokenizer 残留
    merged.forEach(function (ent) {
      ent.word = ent.word.replace(/##/g, '').replace(/\s+/g, '').trim();
    });

    return merged;
  }

  /**
   * 将长文本按句号/换行分段
   */
  function splitText(text, maxLen) {
    var segments = [];
    var delimiters = /[。！？\n.!?]/;
    var pos = 0;

    while (pos < text.length) {
      var end = Math.min(pos + maxLen, text.length);
      if (end < text.length) {
        // 在 maxLen 范围内找最后一个分隔符
        var lastDelim = -1;
        for (var i = end; i > pos; i--) {
          if (delimiters.test(text[i])) { lastDelim = i; break; }
        }
        if (lastDelim > pos) end = lastDelim + 1;
      }
      segments.push({ text: text.substring(pos, end), offset: pos });
      pos = end;
    }
    return segments;
  }

  /**
   * 动态加载 JS 脚本
   */
  function loadScript(url) {
    return new Promise(function (resolve, reject) {
      var script = document.createElement('script');
      script.type = 'module';
      // 使用 import 方式加载 ESM 模块
      var code = 'import * as T from "' + url + '"; window.TransformersApi = T;';
      var blob = new Blob([code], { type: 'application/javascript' });
      script.src = URL.createObjectURL(blob);
      script.onload = function () { setTimeout(resolve, 500); };
      script.onerror = reject;
      document.head.appendChild(script);
    });
  }

  function isReady() { return _ready; }
  function isLoading() { return _loading; }
  function getError() { return _error; }

  return {
    load: load,
    recognize: recognize,
    isReady: isReady,
    isLoading: isLoading,
    getError: getError
  };

})();
