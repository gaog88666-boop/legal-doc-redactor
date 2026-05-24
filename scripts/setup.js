/**
 * 一键安装脚本：生成本地 HTTPS 证书
 * 运行方式：npm run setup
 */

const { execSync, spawnSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const certDir = path.join(__dirname, '..', 'certs');
const keyFile = path.join(certDir, 'localhost.key');
const certFile = path.join(certDir, 'localhost.crt');

console.log('');
console.log('🔧 法律文件脱密工具 — 初始化设置');
console.log('=====================================');

// 步骤1：确保 certs 目录存在
if (!fs.existsSync(certDir)) {
  fs.mkdirSync(certDir, { recursive: true });
}

// 步骤2：检查是否已有证书
if (fs.existsSync(keyFile) && fs.existsSync(certFile)) {
  console.log('✅ 证书已存在，跳过生成步骤。');
  console.log('   如需重新生成，请先删除 certs/ 目录再运行此脚本。');
} else {
  console.log('📜 正在生成本地 HTTPS 证书...');

  // 检查 openssl 是否可用
  const opensslCheck = spawnSync('which', ['openssl']);
  if (opensslCheck.status !== 0) {
    console.error('❌ 找不到 openssl 命令。请安装 openssl 后再试。');
    process.exit(1);
  }

  try {
    execSync(
      `openssl req -x509 -newkey rsa:2048 -keyout "${keyFile}" -out "${certFile}" -days 3650 -nodes -subj "/CN=localhost" -addext "subjectAltName=DNS:localhost,IP:127.0.0.1"`,
      { stdio: 'pipe' }
    );
    console.log('✅ 证书生成成功！');
    console.log(`   密钥文件：${keyFile}`);
    console.log(`   证书文件：${certFile}`);
  } catch (err) {
    console.error('❌ 证书生成失败：', err.message);
    process.exit(1);
  }
}

console.log('');
console.log('⚠️  下一步（重要）：信任本地证书');
console.log('-------------------------------------');
console.log('   需要在 Mac 的"钥匙串访问"中信任此证书，');
console.log('   否则 Word 会拒绝加载插件。');
console.log('');
console.log('   操作步骤：');
console.log('   1. 双击此文件：' + certFile);
console.log('   2. 在"钥匙串访问"中找到 "localhost" 证书');
console.log('   3. 双击它 → 展开"信任"部分');
console.log('   4. 将"使用此证书时"改为"始终信任"');
console.log('   5. 关闭窗口，输入 Mac 开机密码确认');
console.log('');
console.log('完成后，运行 npm start 启动服务器。');
console.log('');
