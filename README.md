# 恩山摸鱼助手 (excel) · right.com_to_excel

[![License: MIT](https://img.shields.io/badge/License-MIT-217346?style=flat-square)](LICENSE)
[![Tampermonkey](https://img.shields.io/badge/Tampermonkey-supported-217346?style=flat-square)](https://www.tampermonkey.net/)
[![Discuz! X3.5](https://img.shields.io/badge/Discuz!-X3.5-217346?style=flat-square)](https://www.right.com.cn/)

把恩山无线论坛 ([right.com.cn](https://www.right.com.cn/)) 伪装成 Excel 表格的 Tampermonkey 脚本。
老板路过,屏幕上只有一个 `2026_Notes.xlsx - Excel` —— 一个合格的摸鱼工具,就该长这样。

## 📋 预览

开启后的界面大致长这样(纯文字版示意,实际更精致):

```
┌──────────────────────────────────────────────────────────────────┐
│ [X] 2026_Notes.xlsx - Excel                                       │ ← 标题栏 (Office Green)
│  文件  开始  插入  页面布局  公式  数据  审阅  视图                │ ← 菜单栏
├──────────────────────────────────────────────────────────────────┤
│ 📋粘贴 | DengXian 11 | B I U | 自动换行 | 合并后居中             │ ← Ribbon 工具栏
├──────────────────────────────────────────────────────────────────┤
│ A1 │ fx │ 恩山无线论坛 > 路由器 > [新帖] AX86U 梅林固件刷机教程  │ ← 公式栏 (面包屑)
├──┬───────────────────────────────────────────────────────────────┤
│  │   A (用户/ID)               │ B (主题 / 内容)                │ ← 列标头
├──┼─────────────────────────────┼────────────────────────────────┤
│ 1 │ @kfc_chinese               │ [新帖] AX86U 梅林固件刷机教程   │
│ 2 │ @shadowfax                 │ [求助] N1 引导 EmuELEC 失败     │
│ 3 │ @cisco_lover               │ [原创] 折腾 OpenWrt 一周小结    │
│ 4 │ ...                                                               │
├──┴───────────────────────────────────────────────────────────────┤
│ ◀ ▶ │ Sheet1 │ Sheet2 │ Sheet3 │ ...                              │ ← Sheet 标签 (翻页)
├──────────────────────────────────────────────────────────────────┤
│ 就绪                                          -------+-- 100%    │ ← 状态栏
└──────────────────────────────────────────────────────────────────┘

右上角两个浮动按钮 (Excel 绿,融入整体):
  [摸鱼模式]  [全局图片]   ← 配色跟顶部一脉相承,不会被一眼看穿
```

## ✨ 特性

- **完整 Excel UI 仿真** — 标题栏 / 菜单 / Ribbon / 公式栏 / 列标头 / Sheet 标签 / 状态栏,七件套齐活
- **公式栏变面包屑** — `fx` 公式栏显示 `恩山无线论坛 › 版块 › 帖子标题`,可直接点击跳转
- **Sheet 标签翻页** — 底部 Sheet 替代论坛原翻页器,点击翻页或用快捷键
- **图片策略** — 默认全藏,每张图旁边一个内嵌按钮可单图切换,右上角浮动按钮一键全局切换
- **论坛杂物清理** — 火热标签、置顶/精华/推荐徽章、认证图标、DIY 块、QQ 分享、第三方图标等统统藏掉
- **状态持久化** — Excel 模式开关写入 `localStorage`,刷新页面不丢
- **快捷键**:
  - `Ctrl+Shift+X` — 切换 Excel 模式 / 正常模式
  - `Ctrl+Shift+R` — AJAX 翻页后手动重新初始化(一般不需要)

## 📦 安装

1. 给浏览器装 [Tampermonkey](https://www.tampermonkey.net/)
   - [Chrome / Edge](https://chrome.google.com/webstore/detail/tampermonkey/dhdgffkkebhmkfjojejmpbldmpobfkfo)
   - [Firefox](https://addons.mozilla.org/firefox/addon/tampermonkey/)
2. 安装脚本,任选一种方式:
   - **从 GitHub 安装**: 下载 `right_excel.user.js` → 拖入 Tampermonkey 面板
   - **从源码安装**: Tampermonkey 面板 → "实用工具" → 把脚本文件拖进去
3. 打开 [恩山无线论坛](https://www.right.com.cn/) 任意页面,按 `Ctrl+Shift+X` 启用

> 🎯 **未来计划**: 发布到 [Greasy Fork](https://greasyfork.org/),获得自动更新和评论。

## ⌨️ 使用说明

### 快捷键

| 快捷键 | 功能 |
|--------|------|
| `Ctrl+Shift+X` | 切换 Excel 模式 / 正常模式 (状态记在 localStorage) |
| `Ctrl+Shift+R` | 翻到下一页 / AJAX 后重新初始化 |

### 浮动按钮(右上角)

- **摸鱼模式按钮** — Excel 模式总开关
- **全局图片按钮** — 一键显示/隐藏当前帖子所有图片 (默认全部隐藏)

### 内嵌图片按钮

每个帖子内图片左侧都有一个内嵌按钮 (📷/🚫),可单图切换显示状态。

## 🔧 适配说明

本脚本基于 Discuz! **X3.5** 的 DOM 结构编写。如果恩山论坛升级导致脚本失效,请提 Issue。

### 关键选择器映射

| 功能 | 选择器 | 备注 |
|------|--------|------|
| 顶部导航 | `#nv` | X3.5 新版,旧版为 `#nv_ph` |
| 帖子正文容器 | `.t_f` | X3.5 默认 lazyload,无 `zoom` 类 |
| 翻页容器(顶部) | `#pgt` | X3.5 顶部也有 pgt |
| 翻页容器(底部) | `.pgs` | X3.5 已废弃 `fd_page_bottom` |
| 列表表格 | `#threadlisttableid` | 版块/首页主题列表 |
| DIY 区域 | `#diy1` `#diy3` `#diy4` | 恩山版块页用了 `#diy4` 作"推荐主题" |
| 火热标签 | `.theatlevel` | `<span class="tbox theatlevel" title="热度: 635">火...</span>` |
| 认证图标 | `img[alt="手机认证"]` / `img[src*="/v25.png"]` | 恩山手机认证特定文件名 |

### 二期隐藏细节(v1.0 → v1.1,实测反馈驱动)

针对恩山实际页面调过的事项:

- **火热度标签** `.theatlevel` / `.threadhot` / `.heatbox`
- **精华/置顶/推荐徽章** `.ico-top` `.ico-hot` `.ico-digest` `.goods` `.badge`
- **Stamp 小图** `img[alt="新人帖"]` / `img[alt="原创"]` / `img[alt="精品"]` / `img[src*="/stamp/"]`
- **手机/实名认证** `img[alt="手机认证"]` / `img[title="手机认证"]` / `img[src*="/v25.png"]` / `img[src*="/mobile.png"]`
- **推荐主题 DIY 区** 恩山用 `#diy4`,藏 `#diy3` `#diy4` `#diyforumdisplaybottom` `#diy_thread_bottom`
- **多页跳转列表** `.tps`(那个 `2 3 4 ... 43` 的快速翻页)
- **第三方图标** `img[alt="QQ好友和群"]` / `img[alt="QQ空间"]` / `img[alt="QQ登录"]`

> ⚠️ **副作用提醒**: `img[alt=""]` 和 `img[alt="img"]` 这两条对所有空 alt 图片生效。极少数 Discuz! 表情或静态资源也可能被藏。如果发现表情也没了,可以把这两条从脚本里删掉。

### X3.5 vs X3.4 差异

| 项 | CHH 版 (X3.4) | 恩山版 (X3.5) |
|----|---------------|---------------|
| 域名 | `chiphell.com` | `right.com.cn` |
| Excel 标题 | `Hardware_Discussion_2026.xlsx` | `2026_Notes.xlsx` |
| localStorage key | `chh_excel_mode` | `right_excel_mode` |
| 顶部导航 ID | `#nv_ph` | `#nv` |
| 图片选择器 | `.t_f img.zoom` | `.t_f img`(无 zoom 类) |
| 全局图片按钮配色 | 默认灰 / 显示态绿 | 全状态 Office Green |

## 🙏 致谢 / Credits

本脚本站在巨人的肩膀上,传承链如下:

```
NGA 优化摸鱼体验 (kisshang1993/NGA-BBS-Script)
  │
  │  → 核心思路 + 图片策略
  ▼
S1摸鱼助手(excel) (PAY YOUR BILL, Greasy Fork #557042, MIT)
  │
  │  → Excel UI 结构 + Gemini 生成代码
  ▼
CHH摸鱼助手(excel) (darkelf123/chh-to-excel)
  │
  │  → Discuz! X3.4 适配
  ▼
恩山摸鱼助手(excel) ← 本脚本
  │
  │  → Discuz! X3.5 适配 + 二期隐藏优化
  ▼
```

特别感谢以下项目:

- **[kisshang1993/NGA-BBS-Script](https://github.com/kisshang1993/NGA-BBS-Script)** — 摸鱼脚本的开山之作
- **[S1摸鱼助手(excel)](https://greasyfork.org/zh-CN/scripts/557042-s1%E6%91%B8%E9%B1%BC%E5%8A%A9%E6%89%8B-excel)** — Excel 化思路的源头
- **[darkelf123/chh-to-excel](https://github.com/darkelf123/chh-to-excel)** — 同作者的 CHH 版

## 📄 License

[MIT](LICENSE) © 2026 darkelf123

继承自上游项目的 MIT 许可。如果你基于本脚本做修改,请保留原作者署名。

## 🗺️ Roadmap

- [ ] 发布到 [Greasy Fork](https://greasyfork.org/) (自动更新 + 评论)
- [ ] 支持其他 Discuz! X3.5 论坛(泛化匹配)
- [ ] 自定义配色(从绿色改成 Office Blue / 暗色等)
- [ ] 公式栏增强:鼠标悬停时自动复制面包屑路径
- [ ] 导出当前帖子为真实的 `.xlsx` 文件(满足"看见 Excel 就想双击打开"的强迫症)
- [ ] 配合 `?page=N` 动态 URL,真正实现 Sheet 翻页而无需刷新

## 🐛 已知问题

- 极少数 Discuz! 表情会被空 alt 规则误藏(见上面"副作用提醒")
- AJAX 翻页后可能需要手动按 `Ctrl+Shift+R` 重新初始化(会在未来版本用 MutationObserver 解决)
- 不兼容 Discuz! X3.4 及更早版本(选择器不同)

---

💚 *If this script saved your job, consider starring the repo.* ⭐
