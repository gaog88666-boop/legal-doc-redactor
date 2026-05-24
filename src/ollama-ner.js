/* =====================================================
   ollama-ner.js — Ollama 本地大模型命名实体识别
   通过本地 server.js (https://localhost:3001) 代理调用
   Ollama API，支持 qwen2.5、llama3.2 等中文能力强的模型

   识别类别：person（人名）、org（公司/机构）、address（地址）
   ===================================================== */

var OllamaNER = (function () {

  var SERVER_URL = 'https://localhost:3001';

  /**
   * 检查本地服务器 & Ollama 状态
   * @param {string} modelName  如 'qwen2.5:7b'
   * @returns {Promise<{ok: boolean, message: string}>}
   */
  async function checkStatus(modelName) {
    var model = (modelName || 'qwen2.5:7b').trim();
    try {
      var resp = await fetch(
        SERVER_URL + '/api/ollama-status?model=' + encodeURIComponent(model),
        { signal: AbortSignal.timeout(8000) }
      );
      if (!resp.ok) throw new Error('服务器返回 ' + resp.status);
      var data = await resp.json();

      if (data.ok && data.modelAvailable) {
        return { ok: true, message: '✅ 已连接，模型 ' + model + ' 可用' };
      } else if (data.ok) {
        var avail = (data.models || []).join(', ') || '（无）';
        return {
          ok: false,
          message: '❌ 未找到模型 ' + model + '\n' +
                   '已安装：' + avail + '\n' +
                   '请运行：ollama pull ' + model
        };
      } else {
        return {
          ok: false,
          message: '❌ Ollama 未运行\n请先打开 Ollama App，再运行 node server.js'
        };
      }
    } catch (e) {
      if (e.name === 'TimeoutError' || e.name === 'AbortError') {
        return { ok: false, message: '❌ 连接超时\n请先运行 node server.js' };
      }
      return {
        ok: false,
        message: '❌ 无法连接到本地服务器 (https://localhost:3001)\n请先运行 node server.js'
      };
    }
  }

  /**
   * 对文本进行命名实体识别
   * @param {string}   text       完整文档文本
   * @param {string}   modelName  模型名称
   * @param {function} onProgress 进度回调 function(current, total)
   * @returns {Promise<Array>} [{category, original, index, endIndex}]
   */
  async function recognize(text, modelName, onProgress) {
    var model = (modelName || 'qwen2.5:7b').trim();
    var segments = _splitText(text, 2000);
    var total    = segments.length;
    var allEntities = [];

    for (var i = 0; i < segments.length; i++) {
      onProgress && onProgress(i + 1, total);
      try {
        var entities = await _recognizeChunk(segments[i].text, model);
        entities.forEach(function (ent) {
          if (!ent || !ent.original) return;

          // 清理：去除首尾空白、换行；拆分因合并产生的"X，Y"情况
          var cleaned = ent.original
            .trim()
            .replace(/[\n\r]/g, '')
            .replace(/\s+/g, ' ');

          // 如果模型把两个实体用顿号/逗号连在一起，取第一个
          var firstPart = cleaned.split(/[，,、]/)[0].trim();
          if (firstPart.length >= 2) cleaned = firstPart;

          if (cleaned.length < 2) return;

          allEntities.push({
            category: ent.category || 'other',
            original: cleaned,
            index:    segments[i].offset,
            endIndex: segments[i].offset + cleaned.length
          });
        });
      } catch (e) {
        console.warn('OllamaNER 第 ' + (i + 1) + ' 段失败:', e.message);
      }
    }

    // 去重（相同原文保留第一条）
    var seen = {};
    return allEntities.filter(function (ent) {
      if (seen[ent.original]) return false;
      seen[ent.original] = true;
      return true;
    });
  }

  /* ── 内部函数 ─────────────────────────────────────────── */

  /**
   * 对单个文本段调用 Ollama 进行 NER
   */
  async function _recognizeChunk(text, model) {
    var prompt =
      '你是法律文件敏感信息识别专家。从以下文本识别敏感实体，输出 JSON 数组。\n\n' +

      '【核心要求：输出完整名称，绝不截断】\n' +
      '- 人名：姓名完整（"张伟明"，不要只写"伟明"）\n' +
      '- 公司/机构：全称含后缀（"中国建设银行股份有限公司深圳南山支行"，不要只写"建设银行"）\n' +
      '- 地址：从省/市到门牌号（"广东省深圳市南山区科技南路18号"，不要只写"南山区"）\n' +
      '- 有简称和全称时，以全称为准\n\n' +

      '其他规则：\n' +
      '1. 每个实体单独一条，不合并\n' +
      '2. 忽略合同角色称谓：甲方、乙方、丙方、买方、卖方、出借人、借款人、\n' +
      '   委托方、受托方、发包方、承包方、分包方、质权人、抵押人等\n' +
      '3. 忽略职衔/头衔本身：CEO、CFO、Chief Executive Officer、Director、\n' +
      '   Managing Director、General Manager、总经理、董事长、法定代表人 等\n' +
      '4. 人名不含职称（"张三律师"→"张三"，"王四总经理"→"王四"）\n' +
      '5. 律师事务所 → org 类别\n\n' +

      '正确示例：\n' +
      '✅ 中国建设银行股份有限公司深圳南山支行（org）  ❌ 错误：建设银行\n' +
      '✅ 张伟明（person）  ❌ 错误：伟明\n' +
      '✅ 广东省深圳市南山区科技南路18号（address）  ❌ 错误：南山区\n\n' +

      '只输出 JSON 数组，无其他内容：\n' +
      '[{"original":"原文","category":"person 或 org 或 address"}]\n' +
      '无实体时返回 []\n\n' +
      '文本：\n' + text;

    var resp = await fetch(SERVER_URL + '/api/ollama', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model:    model,
        messages: [{ role: 'user', content: prompt }],
        stream:   false
      })
    });

    if (!resp.ok) throw new Error('代理服务器返回 ' + resp.status);
    var data = await resp.json();
    if (data.error) throw new Error(data.error);

    var content = (data.message && data.message.content) || '';

    // 从回复中提取 JSON 数组（模型有时会加前缀说明文字）
    var jsonMatch = content.match(/\[[\s\S]*?\]/);
    if (!jsonMatch) return [];
    try {
      var parsed = JSON.parse(jsonMatch[0]);
      return Array.isArray(parsed) ? parsed : [];
    } catch (e) {
      return [];
    }
  }

  /**
   * 按句子边界切分文本，每段不超过 maxLen 字符
   * 相邻段之间保留 OVERLAP 字符的重叠，确保跨段实体能被完整识别
   */
  function _splitText(text, maxLen) {
    var OVERLAP    = 200; // 前后重叠字符数
    var segments   = [];
    var delimiters = /[。！？\n\r.!?]/;
    var pos        = 0;

    while (pos < text.length) {
      var end = Math.min(pos + maxLen, text.length);
      if (end < text.length) {
        // 在 maxLen 范围内找最后一个句子边界
        for (var i = end; i > pos; i--) {
          if (delimiters.test(text[i])) { end = i + 1; break; }
        }
      }
      segments.push({ text: text.substring(pos, end), offset: pos });

      // 下一段从 (end - OVERLAP) 开始，保留上下文
      var nextPos = end - OVERLAP;
      if (nextPos <= pos) nextPos = end; // chunk 太短时不重叠
      pos = nextPos;
    }
    return segments;
  }

  return {
    checkStatus: checkStatus,
    recognize:   recognize
  };

})();
