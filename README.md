# 羊城晚报返稿工具

纯前端网页工具，零服务器成本。通过 GitHub Pages + GitHub API 实现文档上传/下载。

## 工作流程

```
1. 上传 → 网页通过 GitHub API 把 .docx 推送到仓库的 before/ 文件夹
2. 处理 → 你（或其他 AI）读取 before/ 文件，处理后推送到 after/ 文件夹
3. 下载 → 回到网页，从 after/ 文件夹下载已处理的文件
```

## 部署（3 分钟）

### 1. 启用 GitHub Pages

1. 打开你的仓库 → Settings → Pages
2. Source 选择 **Deploy from a branch**
3. Branch 选择 **main**，文件夹选择 **/ (root)** 或 **/docs**
4. 保存

> 如果你把这个 `index.html` 放在仓库根目录，就选 `/ (root)`
> 如果放在 `docs/` 子目录，就选 `/docs`

### 2. 访问网页

部署完成后，访问：
```
https://<你的用户名>.github.io/<仓库名>/
```

### 3. 配置 Token

第一次使用时：
1. 点击「⚙️ 仓库配置」
2. 填入 GitHub Token（需要 `repo` 权限的 Personal Access Token）
3. 填入仓库名，如 `CodingGeoff/ycwb-word-formatter`
4. 点击「保存配置」→「测试连接」

Token 保存在浏览器 localStorage 中，不会发送到任何第三方。

## 创建 GitHub Token

1. 打开 https://github.com/settings/tokens
2. 点击 **Generate new token (classic)**
3. 勾选 **repo**（完整仓库权限）
4. 生成后复制 `ghp_xxxx...`

## 文件限制

- GitHub Contents API 单文件上限 **1MB**（base64 编码后）
- 一般的 .docx 文档在 100KB-500KB 范围内，完全够用
- 如果超过 1MB，会提示上传失败

## 技术细节

- 纯 HTML/CSS/JS，无后端服务器
- 所有数据通过 GitHub REST API 直接传输
- Token 存储在浏览器本地，安全私密
- 移动端适配，手机/电脑均可使用

---

## ⚡ 纯本地版：`返稿神器.html`

上面这套流程要配 Token、要往仓库推文件。日常返稿其实不需要这么重——
`返稿神器.html` 是单文件网页，**双击打开、拖入 docx、点下载**，全程不联网、文件不出本机。

### 它做四件事

1. **接受全部修订，保留批注**（插入留下、删除移走、段落标记合并、格式变化落定）
2. **改文件名**：`羊城晚报` → `羊城晚报返稿`，顺手去掉 `(1)` / `- 副本`
3. **日期补齐 8 位**：`261114`、`1114`、`2026-11-14` 一律变 `20261114`
4. **译者 / 审校缺失时去正文里找**：扫 `翻译|某某`、`审校|某某` 补进文件名

### 产出示例

```
before  20261108-羊城晚报-一座桥的APEC时间，伶仃洋上八千万次奔赴-徐芷晴译-盛嘉审.docx
after   20261108-羊城晚报返稿-一座桥的APEC时间，伶仃洋上八千万次奔赴-徐芷晴译-盛嘉审.docx
```

### 为什么不会把文件搞坏

重打包 zip 时只重写 `word/document.xml` 和 `word/settings.xml`，
**其余部件按原始压缩字节整段搬运**，不重新压缩、不改 CRC。
实测一份 19 部件、14 条批注的稿子，产出后 17 个部件逐字节一致，
正文与人工「接受全部修订」的结果完全相同。

### 浏览器要求

需要 `DecompressionStream`：Chrome 103+ / Edge / Firefox 113+ / Safari 16.4+。
老式 `.doc` 读不了，请先「另存为 .docx」。
