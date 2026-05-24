/* =====================================================
   redactor.js — 脱密核心逻辑
   负责：正则识别、占位符生成
   ===================================================== */

var Redactor = (function () {

  // 类别配置：中文标签、占位符前缀、徽章颜色
  var CATEGORIES = {
    person:  { label: '人名',    prefix: '人名',  color: '#7C5CBF' },
    org:     { label: '公司/机构', prefix: '公司', color: '#3D7EBD' },
    amount:  { label: '金额',    prefix: '金额',  color: '#2A9E6E' },
    date:    { label: '日期',    prefix: '日期',  color: '#B07A28' },
    phone:   { label: '电话',    prefix: '电话',  color: '#C96442' },
    id:      { label: '证件号',  prefix: '证件号', color: '#B54B4B' },
    address: { label: '地址',    prefix: '地址',  color: '#2A8B8A' },
    email:   { label: '邮箱',    prefix: '邮箱',  color: '#A8507A' },
    other:   { label: '其他',    prefix: '信息',  color: '#7A7A8A' }
  };

  // 正则识别规则（顺序很重要，身份证/银行账号要在手机号之前检测）
  var PATTERNS = [
    // 身份证（18位，优先级高，避免被手机号规则误匹配）
    {
      category: 'id',
      regex: /[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]/g
    },
    // 中国手机号
    {
      category: 'phone',
      regex: /(?<!\d)1[3-9]\d{9}(?!\d)/g
    },
    // 座机号（含区号）
    {
      category: 'phone',
      regex: /0\d{2,3}[-\s]\d{7,8}/g
    },
    // 美国电话
    {
      category: 'phone',
      regex: /(?:\+1[\s-]?)?\(?\d{3}\)?[\s.-]\d{3}[\s.-]\d{4}/g
    },
    // 银行账号（16-19位纯数字，排除已匹配的身份证/手机号）
    {
      category: 'id',
      regex: /(?<!\d)\d{16,19}(?!\d)/g
    },
    // 带横线格式银行卡/信用卡（如 1234-5678-9012-3456）
    {
      category: 'id',
      regex: /\d{4}[-\s]\d{4}[-\s]\d{4}[-\s]\d{4}(?:[-\s]\d{1,4})?/g
    },
    // 护照号（带关键词，如"护照号E12345678"或"Passport: A12345678"）
    {
      category: 'id',
      regex: /(?:护照号?|Passport\s*(?:No\.?|number)?)\s*[:：]?\s*[A-Z]\d{8}/gi
    },
    // 邮箱
    {
      category: 'email',
      regex: /[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g
    },
    // 金额（人民币/美元/欧元等）
    {
      category: 'amount',
      regex: /(?:人民币|RMB|CNY|USD|美元|€|EUR|￥|¥)\s*[\d,，]+(?:\.\d+)?\s*(?:亿元|万元|千元|百元|元|亿|万)?|[\d,，]+(?:\.\d+)?\s*(?:亿元|万元|千元|百元)/g
    },
    // 日期（中文格式：2024年3月15日）
    {
      category: 'date',
      regex: /\d{4}年\d{1,2}月\d{1,2}日/g
    },
    // 日期（英文月份：January 1, 2024 / 1 January 2024）
    {
      category: 'date',
      regex: /(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s+\d{4}|\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}/gi
    },
    // 日期（数字格式：2024-03-15 / 2024/03/15）
    {
      category: 'date',
      regex: /\d{4}[-\/]\d{1,2}[-\/]\d{1,2}/g
    }
  ];

  // 法律合同定义术语 — 不应被识别为人名/公司
  var LEGAL_STOPWORDS = new Set([
    // English job titles / roles (should not be treated as person/org names)
    'chief executive officer','ceo','chief financial officer','cfo',
    'chief operating officer','coo','chief technology officer','cto',
    'chairman','chairperson','president','vice president','vp',
    'managing director','md','executive director','general manager',
    'director','manager','officer','counsel','general counsel',
    'attorney','solicitor','notary','secretary','treasurer',
    'authorized signatory','authorized representative','authorized person',
    'legal representative','corporate representative',

    // English contract parties
    'lender','lenders','borrower','borrowers','party','parties',
    'guarantor','guarantors','obligor','obligors','agent','agents',
    'trustee','trustees','creditor','creditors','debtor','debtors',
    'vendor','vendors','purchaser','purchasers','buyer','buyers',
    'seller','sellers','lessor','lessors','lessee','lessees',
    'licensor','licensors','licensee','licensees','employer','employers',
    'employee','employees','contractor','contractors','subcontractor','subcontractors',
    'client','clients','consultant','consultants','principal','principals',
    'assignor','assignors','assignee','assignees','pledgor','pledgors',
    'pledgee','pledgees','mortgagor','mortgagors','mortgagee','mortgagees',
    'indemnitor','indemnitors','indemnitee','indemnitees',
    'beneficiary','beneficiaries','counterparty','counterparties',
    'facility','obligee','obligees',
    // Chinese contract parties
    '甲方','乙方','丙方','丁方','戊方',
    '出借方','借款方','质权人','出质人',
    '买方','卖方','出租方','承租方',
    '委托方','受托方','被委托方',
    '转让方','受让方','发包方','承包方','分包方',
    '抵押权人','抵押人','保证人','被保证人',
    '债权人','债务人','出卖人','买受人',
  ]);

  /**
   * 判断文本是否为法律合同术语（不应被识别为敏感信息）
   */
  function isLegalStopword(text) {
    if (!text) return false;
    return LEGAL_STOPWORDS.has(text.toLowerCase().trim());
  }

  /**
   * 扫描文本，返回所有匹配项（去重、去交叉）
   * @param {string} text
   * @returns {Array} [{category, original, index, endIndex}]
   */
  function scanText(text) {
    var allMatches = [];
    var usedRanges = []; // 记录已占用的字符范围，避免重复匹配

    PATTERNS.forEach(function (pattern) {
      // 每次重置正则的 lastIndex
      pattern.regex.lastIndex = 0;
      var match;
      while ((match = pattern.regex.exec(text)) !== null) {
        var start = match.index;
        var end = match.index + match[0].length;
        var value = match[0].trim();

        // 跳过太短的匹配（避免误匹配）
        if (value.length < 2) continue;

        // 跳过法律合同定义术语（如甲方、Lender 等）
        if (isLegalStopword(value)) continue;

        // 检查是否与已有匹配重叠
        var overlaps = usedRanges.some(function (r) {
          return start < r.end && end > r.start;
        });
        if (overlaps) continue;

        usedRanges.push({ start: start, end: end });
        allMatches.push({
          category: pattern.category,
          original: value,
          index: start,
          endIndex: end
        });
      }
    });

    // 按出现位置排序
    allMatches.sort(function (a, b) { return a.index - b.index; });
    return allMatches;
  }

  /**
   * 生成占位符，例如 [人名A]、[人名B]、[人名AA]…
   * @param {string} category
   * @param {Array} existingItems - 已有的映射表条目
   * @returns {string} 占位符字符串
   */
  function generatePlaceholder(category, existingItems) {
    var prefix = CATEGORIES[category] ? CATEGORIES[category].prefix : '信息';
    var letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';

    // 找出同类别已使用的占位符
    var used = {};
    existingItems.forEach(function (item) {
      if (item.category === category) {
        used[item.placeholder] = true;
      }
    });

    // 生成下一个可用字母序号
    for (var i = 0; i < letters.length; i++) {
      var candidate = '[' + prefix + letters[i] + ']';
      if (!used[candidate]) return candidate;
    }
    // 超过26个时用数字
    for (var n = 1; n <= 999; n++) {
      var candidate2 = '[' + prefix + n + ']';
      if (!used[candidate2]) return candidate2;
    }
    return '[' + prefix + 'X]';
  }

  /**
   * 获取类别配置
   */
  function getCategoryConfig(category) {
    return CATEGORIES[category] || CATEGORIES.other;
  }

  /**
   * 获取所有类别列表（用于下拉菜单）
   */
  function getAllCategories() {
    return Object.keys(CATEGORIES).map(function (key) {
      return { key: key, label: CATEGORIES[key].label };
    });
  }

  return {
    scanText: scanText,
    generatePlaceholder: generatePlaceholder,
    getCategoryConfig: getCategoryConfig,
    getAllCategories: getAllCategories,
    isLegalStopword: isLegalStopword
  };

})();
