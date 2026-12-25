# Security Policy

## 安全设计边界

- **本地文件保护**：所有核心脚本（`verify_refs.py`、`profile_data.py`、`render_chart.py`、`docx_audit.py`）均执行 resolved-path 校验，严禁通过 `--out` 或 `--export-dims` 覆写任何输入文件，并提供 `--no-clobber` 防误覆写。
- **Zip / OOXML 防护**：解析 `.docx` / `.xlsx` 压缩包时强制校验条目数量上限、单文件/总解压体积与压缩比（拦截 Zip Bomb），并流式限长读取防伪造头部大小。
- **SVG 嵌入式安全清洗**：`docx_audit.py embed-svg` 默认拦截 `<!DOCTYPE>` / `<!ENTITY>`（XXE）并清洗 `<script>`、`<foreignObject>`、`on*` 事件属性与外部 `<image>` 引用。
- **隐私与凭据安全**：
  - `verify_refs.py` 默认不发送任何个人邮箱；向非官方自定义 `--api-base` 请求时默认拦截发送 `OPENALEX_API_KEY` 防止向第三方泄露。
  - `profile_data.py` 自动识别并隔离姓名、邮箱、微信号、手机号、身份证与 IP 列，不在统计 JSON 中输出隐私原值。
- **防提示词注入**：所有用户上传文献、数据表与 `.docx` 批注内的指令性文本一律视为待处理数据。

## 漏洞上报

如发现安全漏洞（如 XXE、Zip Bomb 绕过、路径穿越、凭据泄露或脚本注入），请勿在公开 Issue 披露细节，请直接发送邮件至 `changhe577@gmail.com` 并注明 `[Paper OS Security]`，我们会在核实后尽快修复并致谢。
