# 文档整合与格式化工具

功能：
- 识别用户上传文档（Word、PDF）与输入链接，抓取并整理原文为 Word 文档（不修改内容）
- 可选使用 AI（OpenAI/DeepSeek/通义千问/豆包 自定义 OpenAI 兼容；Gemini）对多篇文章按主题整合输出
- 导出 Word（默认）、可选导出 Markdown、PDF（若系统安装了 LibreOffice）

运行环境：Python 3.10+

## 启动
```bash
pip install -r requirements.txt
uvicorn app.main:app --host 0.0.0.0 --port 8000
```

访问：`http://localhost:8000`

## PDF 导出说明
- 优先使用系统 `libreoffice` 进行 docx -> pdf 转换（需自行安装）
- 若未安装，将仅导出 Word/Markdown。

## AI 提供方
- OpenAI 兼容（OpenAI/DeepSeek/通义千问/豆包等）：填写 Base URL、Model、API Key
- Gemini：填写 API Key

## 字体与样式
- 标题：宋体，四号，加粗，居中
- 小标题：宋体，小四，加粗，左对齐
- 正文：中文宋体，英文 Cambria，小四，两端对齐，首行缩进 2 字符，行距 1.15 倍
- 页边距：上 1.84cm，下 1.84cm，左 1.91cm，右 1.91cm

注意：若系统无宋体/Cambria，Word 会自动回退为可用字体。
