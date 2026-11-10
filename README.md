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
