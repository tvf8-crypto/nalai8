# wechat-mp-article-layout

公众号文章写作与图文排版 Agent Skill。六步分步确认流程，从选题到排版一站式完成；自动封面配图、去 AI 味正文、合规自查，交付 Word / 飞书文档与可直接粘贴的 HTML 正文。

## 安装

```bash
npx skills add tvf8-crypto/nalai8
```

## 官网

https://tvf8-crypto.github.io/nalai8/

## 目录结构

- `SKILL.md` — Skill 定义（六步流程、触发规则、交付规范）
- `references/` — 排版/封面、风格语气、合规清单
- `scripts/` — 文档构建与 HTML 渲染脚本
- `templates/` — 草稿模板、粘贴卡模板、图标
- `docs/` — 官网静态站点（GitHub Pages 来源）
