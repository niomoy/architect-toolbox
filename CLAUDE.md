# CLAUDE.md

## 必写指令

1. **称呼规则**：每次回复前必须使用"小姬"作为称呼。
2. **决策确认**：遇到不确定的代码设计问题时，必须先询问小姬，不得直接行动。
3. **代码兼容性**：不能写兼容性代码，除非小姬主动要求。

---

## 项目概述

建筑师工具集合 — 纯静态 HTML/CSS/JS 本地工具集，随开随用，零依赖，零后台。

## 标准文件指引

每次开发前，必须阅读以下标准文件：

| 文件 | 路径 | 说明 |
|------|------|------|
| 开发需求规范 | [docs/开发需求规范.md](docs/开发需求规范.md) | 需求模板、评审标准、命名规范 |
| 技术规范 | [docs/技术规范.md](docs/技术规范.md) | 技术栈限制、代码风格、文件结构 |
| 设计规范 | [docs/设计规范.md](docs/设计规范.md) | 配色、字体、间距、阴影、动效 |
| 执行步骤规范 | [docs/执行步骤规范.md](docs/执行步骤规范.md) | 开发流程、自检清单、日志规范 |

## 开发日志规则

- 每天开发结束时，在 `dev-log/YYYY-MM-DD.md` 记录：
  - 今日完成事项
  - 待办事项
  - 遇到的问题和决策
- 日志格式遵循 [docs/执行步骤规范.md](docs/执行步骤规范.md) 中的模板

## 新工具开发流程

```
需求评审 → 技术设计 → 编码实现 → 自检测试 → 上线导航页
```

1. 按 [docs/开发需求规范.md](docs/开发需求规范.md) 模板描述需求，与小姬确认
2. 设计方案与小姬确认后编码
3. 在 `tools/<tool-name>/` 下创建文件，遵循技术规范和设计规范
4. 自检通过后，在 `index.html` 的 `tools` 数组中注册工具卡片

## 项目结构

```
├── index.html              # 工具导航主页（入口）
├── CLAUDE.md               # 本文件
├── docs/                   # 开发规范文档
├── dev-log/                # 开发日志
├── tools/                  # 各独立小工具
└── assets/                 # 公共静态资源
    ├── css/common.css      # 公共样式 + CSS 变量
    ├── js/common.js        # 公共工具函数（ArchTools 命名空间）
    └── images/             # 图片资源
```

## 公共资源使用

- CSS 变量已定义在 `assets/css/common.css`，直接使用 `var(--color-xxx)` 等
- JS 工具函数挂载在 `window.ArchTools`，各工具页面可直接调用
- 新工具必须引入公共 CSS 和 JS：
  ```html
  <link rel="stylesheet" href="../../assets/css/common.css">
  <script src="../../assets/js/common.js"></script>
  ```

## Skill 管理

- 所有 Skill 安装到全局目录 `C:\Users\ywj\.claude\skills\`，不随项目存储
- 安装方式：浏览器下载 ZIP → 解压到上述目录
- 当前已安装：ui-ux-pro-max、document-illustrator、superpowers (14个子技能)
