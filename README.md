# Legal Doc Redactor — Word Add-in

[English](#english) | [中文](#中文)

---

<a name="english"></a>
## English

A **local-first** Microsoft Word Add-in for redacting sensitive information from legal documents before sending them to AI tools (translation, proofreading, legal analysis). All data processing happens on your computer — nothing is uploaded to any server.

### Screenshots

| Chinese UI | English UI |
|---|---|
| ![Chinese UI](screenshots/screenshot-zh.png) | ![English UI](screenshots/screenshot-en.png) |

### How It Works

1. **Detect** — Auto-scan the document with regex rules + local AI (NER model) to identify sensitive entities: names, companies, amounts, dates, phone numbers, ID numbers, addresses, emails
2. **Redact** — Replace sensitive text with placeholders (e.g. `[Person A]`, `[Company B]`, `[Amount C]`) using Word's native Track Changes (Redline) mode
3. **Send to AI** — Copy the redacted text to Claude / ChatGPT for translation or analysis
4. **Restore** — Paste the AI response back into the add-in; it replaces all placeholders with the original values

### Requirements

| | |
|---|---|
| OS | macOS 11+ or Windows 10/11 |
| Word | Microsoft 365 or Office 2021+ (must be signed in) |
| Node.js | v18 or above |
| Network | Only needed for first-time setup |

### Installation — Mac

**1. Install Node.js**

Download the LTS installer from [nodejs.org](https://nodejs.org) and follow the prompts.

**2. Install dependencies**

```bash
cd "/path/to/word-redactor"
npm install
```

**3. Trust the local HTTPS certificate**

```bash
open "/path/to/word-redactor/certs/localhost.crt"
```

In Keychain Access: add to **Login** keychain → double-click the `localhost` cert → expand **Trust** → set to **Always Trust** → confirm with your Mac password.

**4. Load the add-in into Word (first time only)**

```bash
mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
cp "/path/to/word-redactor/manifest.xml" \
   ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```

### Installation — Windows

**1. Install Node.js**

Download the LTS installer from [nodejs.org](https://nodejs.org) and follow the prompts.

**2. Install dependencies**

```cmd
cd "C:\path\to\word-redactor"
npm install
```

**3. Trust the local HTTPS certificate**

Double-click `certs\localhost.crt` → Install Certificate → Current User → Place in **Trusted Root Certification Authorities** → Yes.

**4. Add the add-in to Word (first time only)**

Word → File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs → paste the project folder path → Add Catalog → check "Show in Menu" → OK → restart Word.

### Starting the Server

Run this every time before opening Word:

**Mac:**
```bash
cd "/path/to/word-redactor"
node server.js
```

**Windows:**
```cmd
cd "C:\path\to\word-redactor"
node server.js
```

Keep the terminal window open while using the add-in. Press `Ctrl+C` to stop when done.

Then in Word: **Insert → Add-ins → My Add-ins** → select **Legal Doc Redactor**.

### Placeholder Format

| Category | Placeholder |
|---|---|
| Person | `[Person A]`, `[Person B]` |
| Company / Org | `[Company A]`, `[Org B]` |
| Amount | `[Amount A]` |
| Date | `[Date A]` |
| Phone | `[Phone A]` |
| ID Number | `[ID A]` |
| Address | `[Address A]` |
| Email | `[Email A]` |
| Other | `[Info A]` |

Same source text always maps to the same placeholder throughout the document.

### Restore Safety

When you click **Copy (with prompt)**, the add-in prepends an instruction to the text asking the AI to preserve all `[...]` placeholders unchanged. Before restoring, the add-in checks whether any placeholders were accidentally translated or modified and warns you if so.

### Privacy

- No network calls — the document and mapping table never leave your machine
- The local AI model (Transformers.js) runs entirely in the browser after a one-time ~180 MB download
- The local server binds to `127.0.0.1` only — not accessible from other devices

### Uninstall

**Mac:**
```bash
rm ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/manifest.xml
```

**Windows:** Remove the trusted catalog in Word Trust Center settings, then delete the project folder.

---

<a name="中文"></a>
## 中文

一款**本地运行**的 Microsoft Word 插件，用于在将法律文件发送给 AI 工具（翻译、润色、法律分析）之前，对敏感信息进行脱密处理。所有数据均在本地电脑处理，敏感信息绝不上传至任何服务器。

### 截图

| 中文界面 | 英文界面 |
|---|---|
| ![中文界面](screenshots/screenshot-zh.png) | ![英文界面](screenshots/screenshot-en.png) |

### 工作原理

1. **识别** — 使用正则规则 + 本地 AI（NER 模型）自动扫描文档，识别人名、公司名、金额、日期、手机号、证件号、地址、邮箱等敏感信息
2. **脱密** — 利用 Word 原生修订模式（Redline），将敏感词替换为占位符（如 `[人名A]`、`[公司B]`、`[金额C]`）
3. **发给 AI** — 将脱密文本复制到 Claude / ChatGPT 进行翻译或分析
4. **还原** — 将 AI 回复粘贴回插件，自动将占位符替换为原始真实内容

### 环境要求

| 要求 | 说明 |
|------|------|
| 操作系统 | macOS 11+ 或 Windows 10/11 |
| Word 版本 | Microsoft 365 或 Office 2021+（需已登录微软账号） |
| Node.js | v18 及以上 |
| 网络 | 仅首次安装时需要 |

### 安装步骤 — Mac

**1. 安装 Node.js**

访问 [nodejs.org](https://nodejs.org)，下载 LTS 版本安装包，按提示完成安装。

**2. 安装插件依赖**

```bash
cd "/path/to/word-redactor"
npm install
```

**3. 信任本地 HTTPS 证书**

```bash
open "/path/to/word-redactor/certs/localhost.crt"
```

在钥匙串访问中：添加到"登录"钥匙串 → 双击 `localhost` 证书 → 展开"信任" → 改为"始终信任" → 输入 Mac 开机密码确认。

**4. 在 Word 中加载插件（仅首次）**

```bash
mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef
cp "/path/to/word-redactor/manifest.xml" \
   ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```

### 安装步骤 — Windows

**1. 安装 Node.js**

访问 [nodejs.org](https://nodejs.org)，下载 LTS 版本安装包，按提示完成安装。

**2. 安装插件依赖**

```cmd
cd "C:\path\to\word-redactor"
npm install
```

**3. 信任本地 HTTPS 证书**

双击 `certs\localhost.crt` → 安装证书 → 当前用户 → 受信任的根证书颁发机构 → 是。

**4. 在 Word 中加载插件（仅首次）**

Word → 文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录 → 粘贴项目文件夹路径 → 添加目录 → 勾选"在菜单中显示" → 确定 → 重启 Word。

### 每次启动

每次使用前，先在终端启动本地服务器：

**Mac：**
```bash
cd "/path/to/word-redactor"
node server.js
```

**Windows：**
```cmd
cd "C:\path\to\word-redactor"
node server.js
```

保持终端窗口开着，再打开 Word。用完后按 `Ctrl+C` 停止服务器。

然后在 Word 中：**插入 → 加载项 → 我的加载项** → 选择**法律文件脱密工具**。

### 占位符格式

| 类别 | 占位符 |
|------|--------|
| 人名 | `[人名A]`、`[人名B]` |
| 公司/机构 | `[公司A]`、`[机构B]` |
| 金额 | `[金额A]` |
| 日期 | `[日期A]` |
| 电话 | `[电话A]` |
| 证件号 | `[证件号A]` |
| 地址 | `[地址A]` |
| 邮箱 | `[邮箱A]` |
| 其他 | `[信息A]` |

相同原文在全文中始终对应同一个占位符。

### 还原安全机制

点击**"复制全文（含提示词）"**时，插件会在文本前自动附加提示词，要求 AI 原样保留所有 `[...]` 占位符。还原前自动检查占位符是否被 AI 篡改或翻译，并在发现问题时给出警告。

### 数据安全

- 零网络传输：文档内容和映射表始终在本地，不发送到任何服务器
- 本地 AI 模型（Transformers.js）在浏览器端运行，首次需下载约 180MB，之后缓存在本机
- 本地服务器仅绑定 `127.0.0.1`，局域网内其他设备无法访问

### 卸载

**Mac：**
```bash
rm ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/manifest.xml
```

**Windows：** 在 Word 信任中心删除对应目录，然后删除项目文件夹即可。
