/**
 * 子集去重逻辑单元测试
 * 运行方式：node test/dedup-test.js
 */
'use strict';

/* ─────────────────────────────────────────────────────────
   从 mapping.js 提取的纯函数（独立于浏览器环境）
   ───────────────────────────────────────────────────────── */

/**
 * 检查 shorter 在 text 中是否有独立出现（不被 longer 覆盖的位置）
 * @returns {number} 1 = 有独立出现，0 = 无
 */
function countStandalone(text, shorter, longer) {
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
    if (!isWithin) return 1;
    pos++;
  }
  return 0;
}

/**
 * 判断 shorter 是否应被移除（是 longer 的子串，且无独立出现）
 */
function shouldRemove(text, shorter, longer) {
  if (shorter === longer) return false;       // 相同字符串不移除
  if (longer.indexOf(shorter) === -1) return false; // 不是子串
  return countStandalone(text, shorter, longer) === 0;
}

/* ─────────────────────────────────────────────────────────
   测试框架
   ───────────────────────────────────────────────────────── */

var passed = 0, failed = 0;

function test(name, fn) {
  try {
    fn();
    console.log('  ✅ ' + name);
    passed++;
  } catch (e) {
    console.error('  ❌ ' + name);
    console.error('     ' + e.message);
    failed++;
  }
}

function assertEqual(actual, expected, msg) {
  if (actual !== expected) {
    throw new Error(
      (msg ? msg + ' — ' : '') +
      '期望: ' + JSON.stringify(expected) + '，实际: ' + JSON.stringify(actual)
    );
  }
}

/* ─────────────────────────────────────────────────────────
   测试用例
   ───────────────────────────────────────────────────────── */

console.log('\n━━ 用例1：建行 vs 建行银行 ━━');

test('短实体仅在长实体内出现 → 移除', function () {
  var text = '甲方将款项转入建行银行账户后，建行银行方面确认收款。';
  assertEqual(shouldRemove(text, '建行', '建行银行'), true, '建行应被移除');
});

test('短实体也独立出现 → 保留', function () {
  var text = '甲方将款项转入建行银行账户，另外建行也接受此类业务。';
  assertEqual(shouldRemove(text, '建行', '建行银行'), false, '建行有独立出现，不应移除');
});

console.log('\n━━ 用例2：中国建设银行股份有限公司深圳分行 ━━');

test('"建设银行" 无独立出现 → 移除', function () {
  var text = '甲方开户行为中国建设银行股份有限公司深圳分行，请汇入该账户。';
  assertEqual(shouldRemove(text, '建设银行', '中国建设银行股份有限公司深圳分行'), true);
});

test('"深圳分行" 无独立出现 → 移除', function () {
  var text = '甲方开户行为中国建设银行股份有限公司深圳分行，请汇入该账户。';
  assertEqual(shouldRemove(text, '深圳分行', '中国建设银行股份有限公司深圳分行'), true);
});

test('"建设银行" 有独立出现 → 保留', function () {
  var text = '中国建设银行股份有限公司深圳分行是甲方开户行，建设银行在全国有众多分支机构。';
  assertEqual(shouldRemove(text, '建设银行', '中国建设银行股份有限公司深圳分行'), false);
});

test('长实体不会被短实体移除', function () {
  var text = '甲方开户行为中国建设银行股份有限公司深圳分行。';
  assertEqual(shouldRemove(text, '中国建设银行股份有限公司深圳分行', '建设银行'), false, '长实体不应被移除');
});

console.log('\n━━ 用例3：张三 vs 张三丰 ━━');

test('张三 vs 张三丰 — 不重叠时两者独立，保留两个', function () {
  var text = '合同由张三和张三丰共同签署。';
  // "张三" 在 "张三和" 中独立出现（不在"张三丰"内）
  assertEqual(shouldRemove(text, '张三', '张三丰'), false, '张三有独立出现，不应移除');
});

test('张三 vs 张三丰 — 仅在张三丰中出现 → 移除', function () {
  var text = '委托代理人张三丰律师代理本案。';
  assertEqual(shouldRemove(text, '张三', '张三丰'), true, '张三仅在张三丰中出现，应移除');
});

test('张三丰 vs 张三 — 长实体永不被移除', function () {
  var text = '委托代理人张三丰律师代理本案。';
  assertEqual(shouldRemove(text, '张三丰', '张三'), false, '张三丰不是张三的子串，不应移除');
});

console.log('\n━━ 边界情况 ━━');

test('完全相同的实体 — 不移除', function () {
  assertEqual(shouldRemove('张三出席。', '张三', '张三'), false, '相同实体不移除');
});

test('不是子串关系 — 不移除', function () {
  assertEqual(shouldRemove('ABC', '北京', '上海'), false, '非子串关系不移除');
});

test('空文本 — 不崩溃', function () {
  assertEqual(shouldRemove('', '张三', '张三丰'), true, '空文本中无独立出现，返回 true');
});

test('实体不在文本中出现 — 不崩溃', function () {
  assertEqual(shouldRemove('完全无关的文本内容', '张三', '张三丰'), true, '未出现时视为无独立出现');
});

/* ─────────────────────────────────────────────────────────
   结果
   ───────────────────────────────────────────────────────── */

console.log('\n' + '─'.repeat(40));
console.log('结果：' + passed + ' 通过，' + failed + ' 失败');
console.log('─'.repeat(40) + '\n');

if (failed > 0) process.exit(1);
