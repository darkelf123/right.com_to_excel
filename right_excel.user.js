// ==UserScript==
// @name         恩山摸鱼助手(excel)
// @namespace    http://tampermonkey.net/
// @version      1.1
// @description  把恩山无线论坛 (right.com.cn) 伪装成 Excel 表格。公式栏变成可点击的层级目录，底部 Sheet 实现翻页，默认隐藏图片。Ctrl+Shift+X 切换模式。
// @author       darkelf123
// @homepageURL  https://github.com/darkelf123/right.com_to_excel
// @supportURL   https://github.com/darkelf123/right.com_to_excel/issues
// @match        *://www.right.com.cn/forum*
// @match        *://www.right.com.cn/thread*
//   上面两条覆盖:
//     - 伪静态 URL: forum-31-1.html / thread-8480956-1-1.html
//     - 动态 URL:   forum.php?mod=viewthread&tid=xxx&page=N  (翻页关键!)
// @grant        GM_addStyle
// @run-at       document-end
// @license MIT
//
// 传承链:
//   NGA 优化摸鱼体验 (kisshang1993/NGA-BBS-Script)
//     → S1摸鱼助手(excel) (PAY YOUR BILL, Greasy Fork #557042)
//       → CHH摸鱼助手(excel) (darkelf123/chh-to-excel)
//         → 恩山摸鱼助手(excel) (本脚本)
//
// 适配说明 (相对 CHH版):
//   - 域名: chiphell.com → right.com.cn
//   - 标题: Hardware_Discussion_2026.xlsx → 2026_Notes.xlsx
//   - localStorage key: chh_excel_mode → right_excel_mode
//   - 导航 ID: #nv_ph → #nv (X3.5 用 #nv)
//   - 删除 hide: #fd_page_bottom (X3.5 不存在)
//   - 补充 hide (X3.5 新增节点): #mu #diynavtop #diy1 #qmenu_menu #fjump_menu #translate #test
//   - 图片选择器: .t_f img.zoom → .t_f img (X3.5 默认 lazyload, 已无 zoom 类, .t_f 容器天然隔离 UI 图标/头像)
//   - 全局图片按钮: 全状态 Office Green 配色 (用户要求: 两种状态都用绿色, 像真 Excel 顶部按钮)
//   - 公式栏首页文字: Chiphell → 恩山无线论坛
//   - 翻页兜底选择器顺序调整 (#pgt 优先, 因为 X3.5 顶部有 pgt 而底部 fd_page_bottom 已废弃)
//   - 二期隐藏: 火热标签 (.theatlevel) / 手机认证图标 / 推荐主题 DIY 区 (#diy4 等) / stamp 图标 / 徽章
// ==/UserScript==

(function() {
    'use strict';

    let isWorkMode = localStorage.getItem('right_excel_mode') === 'true';

    // ==========================================
    // 配色 (Excel 经典 Office Green — 摸鱼伪装的灵魂色)
    // ==========================================
    const COLOR_PRIMARY      = '#217346';   // Excel 经典绿 (按钮主色)
    const COLOR_PRIMARY_DARK = '#105331';   // 略深一档 (hover 用, 但仍像真按钮的 active)
    const COLOR_HOVER_BG     = '#e6f2ea';   // 浅绿 hover 背景
    const COLOR_TEXT         = '#000';
    const COLOR_BORDER       = '#e1e1e1';

    // ==========================================
    // 1. Excel 界面 HTML
    // ==========================================
    const excelHeaderHTML = `
        <div id="excel-fake-header">
            <div class="excel-title-bar">
                <span class="excel-icon">X</span>
                <span class="excel-filename">2026_Notes.xlsx - Excel</span>
            </div>
            <div class="excel-menu-bar">
                <span>文件</span>
                <span class="active">开始</span>
                <span>插入</span>
                <span>页面布局</span>
                <span>公式</span>
                <span>数据</span>
                <span>审阅</span>
                <span>视图</span>
            </div>
            <div class="excel-ribbon">
                <div class="ribbon-group">
                    <div class="ribbon-btn">📋 粘贴</div>
                </div>
                <div class="ribbon-divider"></div>
                <div class="ribbon-group font-settings">
                    <select><option>DengXian</option><option>Calibri</option></select>
                    <select><option>11</option></select>
                    <div class="font-actions"><b>B</b> <i>I</i> <u>U</u></div>
                </div>
                <div class="ribbon-divider"></div>
                <div class="ribbon-group" style="color:#999; font-size:12px; margin-left:10px;">
                    <span style="margin-right:10px">自动换行</span>
                    <span>合并后居中</span>
                </div>
            </div>
            <div class="excel-formula-bar">
                <span class="name-box">A1</span>
                <span class="fx">fx</span>
                <div id="formula-bar-content"></div>
            </div>
            <div class="excel-col-headers">
                <div class="row-idx-blank"></div>
                <div style="flex:1; min-width:120px; border-right:1px solid #d4d4d4;">A (用户/ID)</div>
                <div style="flex:8; border-right:1px solid #d4d4d4;">B (主题 / 内容)</div>
            </div>
        </div>
        <div id="excel-sheet-bar-container">
            <div class="sheet-nav-arrows">
                <span>◀</span><span>▶</span>
            </div>
            <div id="excel-sheets-scroll">
            </div>
            <div class="sheet-add-btn">+</div>
        </div>
        <div id="excel-footer-bar">
            <span>就绪</span>
            <span style="float:right; margin-right:20px;">-------+ -- 100%</span>
        </div>
    `;

    const headerDiv = document.createElement('div');
    headerDiv.innerHTML = excelHeaderHTML;
    document.body.prepend(headerDiv);

    // ==========================================
    // 2. CSS 样式
    // ==========================================
    const css = `
        /* === 切换按钮 (右上角 — 摸鱼模式开关) === */
        /* 注意: 为了"不要一眼看出这不是 Excel"，按钮配色与 Excel 主色完全一致 */
        #excel-toggle-btn {
            position: fixed; top: 5px; right: 85px; padding: 5px 10px;
            background: ${COLOR_PRIMARY}; color: white; opacity: 1; z-index: 999999;
            cursor: pointer; font-size: 12px; font-weight: bold; border-radius: 4px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.2); font-family: 'DengXian', sans-serif;
            border: 1px solid ${COLOR_PRIMARY_DARK};
        }
        #excel-toggle-btn:hover { background: ${COLOR_PRIMARY_DARK}; }

        /* === 全局图片切换按钮 (右上角) === */
        /* 全状态都用 Excel 绿, hover 也用同色系暗绿, 视觉上跟 Excel 顶部色块融为一体 */
        #excel-img-toggle-btn {
            position: fixed; top: 5px; right: 5px; padding: 5px 10px;
            background: ${COLOR_PRIMARY}; color: white; opacity: 1; z-index: 999999;
            cursor: pointer; font-size: 12px; font-weight: bold; border-radius: 4px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.2); font-family: 'DengXian', sans-serif;
            border: 1px solid ${COLOR_PRIMARY_DARK};
        }
        #excel-img-toggle-btn:hover { background: ${COLOR_PRIMARY_DARK}; }

        /* === 图片隐藏 (移植思路来自 NGA 摸鱼体验, 选择器适配恩山 X3.5) === */
        body.excel-mode .t_f img.hld__img-hidden { display: none !important; }

        /* 逐图切换按钮 — Office 风格内嵌按钮, 默认状态融入表格 */
        .excel-img-toggle {
            display: inline-block; margin: 2px 0; padding: 2px 10px;
            background: #fff; border: 1px solid ${COLOR_BORDER}; color: #444;
            font-size: 10pt; border-radius: 2px; cursor: pointer;
            font-family: 'DengXian', sans-serif; line-height: 1.4;
        }
        .excel-img-toggle:hover {
            background: ${COLOR_HOVER_BG}; border-color: ${COLOR_PRIMARY}; color: ${COLOR_PRIMARY};
        }
        .excel-img-toggle.shown { background: ${COLOR_PRIMARY}; color: white; border-color: ${COLOR_PRIMARY_DARK}; }

        /* === 全局重置 === */
        body.excel-mode {
            background: #fff !important;
            font-family: 'DengXian', 'Calibri', sans-serif !important;
            font-size: 11pt !important;
            color: ${COLOR_TEXT} !important;
            margin: 0 !important;
            padding-top: 165px !important;
            padding-bottom: 60px !important;
            overflow-x: hidden !important;
        }

        /* === 隐藏恩山论坛界面元素 (Discuz! X3.5 适配) === */
        body.excel-mode #toptb,
        body.excel-mode #hd,
        body.excel-mode #nv,                /* X3.5 用 #nv, 取代 X3.4 的 #nv_ph */
        body.excel-mode #mu,                /* X3.5 二级导航 */
        body.excel-mode #scbar,
        body.excel-mode #scbar_hot,
        body.excel-mode #ft,
        body.excel-mode #scrolltop,
        body.excel-mode #pt,
        body.excel-mode #diynavtop,         /* X3.5 DIY 顶部 */
        body.excel-mode #diy1,              /* X3.5 DIY 内容区 - 论坛 index 页 */
        body.excel-mode #diy3,              /* X3.5 DIY 3 - 版块页中部 */
        body.excel-mode #diy4,              /* X3.5 DIY 4 - "推荐主题" 块 */
        body.excel-mode #diyfastposttop,    /* X3.5 "快速发帖" 块 */
        body.excel-mode #diyforumdisplaybottom, /* X3.5 版块页底部 DIY */
        body.excel-mode #diy_post_isolation, /* 帖子间 DIY */
        body.excel-mode #diy_thread_bottom,  /* 帖子底部 DIY */
        body.excel-mode #qmenu_menu,
        body.excel-mode #fjump_menu,
        body.excel-mode #translate,         /* 恩山的多语言切换插件 */
        body.excel-mode #test,              /* X3.5 测试节点 */
        body.excel-mode .bm.bml,
        body.excel-mode .bm.bmw.fl,
        body.excel-mode .pgbtn,
        body.excel-mode .focus,
        body.excel-mode .a_mu,
        body.excel-mode .ad,
        body.excel-mode #f_pst,
        body.excel-mode .th,
        body.excel-mode tbody[id^="separatorline"],
        body.excel-mode tbody[id^="stickthread"],
        body.excel-mode #pgt,               /* 顶部翻页器 (X3.5 保留, 顶部也有 pgt) */
        body.excel-mode .pgs                /* .pgs 容器内的翻页 */
        { display: none !important; }

        /* === 火热/精华/置顶/认证 等"非 Excel"标记 (二期隐藏) === */
        /* 火热度 ("火..." 标签) */
        body.excel-mode .theatlevel,
        body.excel-mode .tbox.theatlevel,
        body.excel-mode span.theatlevel,
        body.excel-mode .threadhot,
        body.excel-mode .heatbox,
        /* 精华/置顶/推荐 标记 */
        body.excel-mode .badge,
        body.excel-mode .goods,
        body.excel-mode .ico-top,
        body.excel-mode .ico-hot,
        body.excel-mode .ico-digest,
        body.excel-mode .icon-top,
        body.excel-mode .icon-hot,
        /* Stamp 小图 (新人帖/原创/精品 等) */
        body.excel-mode img[alt="新人帖"],
        body.excel-mode img[alt="原创"],
        body.excel-mode img[alt="精品"],
        body.excel-mode img[alt^="stamp"],
        body.excel-mode img[src*="/stamp/"],
        /* 手机/实名认证图标 (用户栏内, 不影响头像) */
        body.excel-mode img[alt="手机认证"],
        body.excel-mode img[alt="实名认证"],
        body.excel-mode img[title="手机认证"],
        body.excel-mode img[title="实名认证"],
        body.excel-mode img[src*="/v25.png"],            /* 恩山手机认证特定文件 */
        body.excel-mode img[src*="/mobile.png"],
        body.excel-mode img[src*="authicn"],
        body.excel-mode a[href*="op=verify"] img,        /* 包裹认证链接的 img */
        /* 多页跳转 (2/3/4...43 列表) */
        body.excel-mode .tps,
        body.excel-mode span.tps,
        /* 第三方图标 */
        body.excel-mode img[alt="QQ好友和群"],
        body.excel-mode img[alt="QQ空间"],
        body.excel-mode img[alt="QQ登录"],
        body.excel-mode img[alt="查看详细资料"],
        body.excel-mode img[alt=""],
        body.excel-mode img[alt="img"]   /* Discuz! X3.5 占位 */
        { display: none !important; }

        /* === 列表页样式 === */
        body.excel-mode .wp, body.excel-mode #ct, body.excel-mode .mn, body.excel-mode .tl, body.excel-mode .bm_c {
            width: 100% !important; margin: 0 !important; padding: 0 !important; border: none !important; min-width: 0 !important;
        }
        body.excel-mode #threadlisttableid {
            width: 100% !important; border-collapse: collapse !important; table-layout: fixed !important; margin-top: -1px !important;
        }
        body.excel-mode #threadlisttableid tbody { display: table-row-group !important; border: none !important; }
        body.excel-mode #threadlisttableid tr { display: table-row !important; height: 22px !important; }
        body.excel-mode #threadlisttableid td, body.excel-mode #threadlisttableid th {
            padding: 2px 5px !important; border: 1px solid ${COLOR_BORDER} !important; height: 22px !important; line-height: 22px !important;
            font-size: 11pt !important; font-weight: normal !important; background: #fff !important; color: ${COLOR_TEXT} !important;
            white-space: nowrap !important; overflow: hidden !important; text-align: left !important;
        }
        body.excel-mode #threadlisttableid tr:hover td, body.excel-mode #threadlisttableid tr:hover th {
            background: ${COLOR_HOVER_BG} !important; outline: 1px solid ${COLOR_PRIMARY}; z-index: 10;
        }
        body.excel-mode .xst, body.excel-mode a { color: ${COLOR_TEXT} !important; text-decoration: none !important; font-family: 'DengXian'; }
        body.excel-mode #threadlisttableid td.icn,
        body.excel-mode #threadlisttableid td.o,
        body.excel-mode .tps, body.excel-mode .fico-image, body.excel-mode .fico-attachment
        { display: none !important; }
        body.excel-mode th.common em, body.excel-mode th.common em a { color: #999 !important; margin-right: 5px; }

        /* === 帖子正文页样式 === */
        body.excel-mode #postlist, body.excel-mode .plhin, body.excel-mode .pls, body.excel-mode .plc, body.excel-mode .bm {
            background: #fff !important; background-color: #fff !important; background-image: none !important; border: none !important;
        }
        body.excel-mode table.plhin { width: 100% !important; border-collapse: collapse !important; margin-bottom: -1px !important; }

        /* 左侧用户栏 */
        body.excel-mode .pls {
            width: 120px !important; border: 1px solid ${COLOR_BORDER} !important; padding: 5px !important; vertical-align: top !important;
            font-size: 11pt !important; color: #333 !important; text-align: left !important;
        }
        body.excel-mode .pls .avatar, body.excel-mode .pls .tns, body.excel-mode .pls p, body.excel-mode .pls dl, body.excel-mode .pls .md_ctrl, body.excel-mode .pls .o
        { display: none !important; }
        body.excel-mode .pls .pi { padding: 0 !important; margin: 0 !important; border: none !important; text-align: left !important; overflow: hidden; height: auto !important; }
        body.excel-mode .pls .authi { font-weight: normal !important; color: ${COLOR_TEXT} !important; }

        /* 右侧内容栏 */
        body.excel-mode .plc {
            border: 1px solid ${COLOR_BORDER} !important; padding: 5px 10px !important; vertical-align: top !important; width: auto !important;
        }
        body.excel-mode .t_f {
            font-size: 11pt !important; font-family: 'DengXian', sans-serif !important; line-height: 1.4 !important; color: ${COLOR_TEXT} !important;
        }
        body.excel-mode .t_f img {
            display: block !important; max-width: 98% !important; height: auto !important; opacity: 0.9; margin: 5px 0 !important;
        }

        /* 操作按钮 (可见) */
        body.excel-mode .sign, body.excel-mode .modact, body.excel-mode .a_ga { display: none !important; }
        body.excel-mode .pob { padding: 2px 0 !important; background: #fff !important; border: none !important; }
        body.excel-mode .po { text-align: right !important; padding: 0 5px 0 0 !important; margin: 0 !important; }
        body.excel-mode .po a {
            display: inline-block !important; border: 1px solid #ccc !important; padding: 1px 5px !important; margin-left: 5px !important;
            background: #f8f8f8 !important; color: #444 !important; text-decoration: none !important; font-size: 10pt !important; border-radius: 2px;
        }
        body.excel-mode .po a:hover { background: ${COLOR_HOVER_BG} !important; border-color: ${COLOR_PRIMARY} !important; }

        /* === Excel UI 头部样式 === */
        #excel-fake-header { display: none; }
        body.excel-mode #excel-fake-header { display: block; position: fixed; top: 0; left: 0; width: 100%; z-index: 9999; background: #f3f2f1; border-bottom: 1px solid #ccc; }
        .excel-title-bar { background: ${COLOR_PRIMARY}; color: white; padding: 5px 10px; font-size: 12px; display: flex; align-items: center; }
        .excel-icon { background: white; color: ${COLOR_PRIMARY}; padding: 0 4px; margin-right: 10px; font-weight: bold; border-radius: 2px; font-size: 10px;}
        .excel-menu-bar { background: ${COLOR_PRIMARY}; color: #eee; display: flex; font-size: 13px; padding-top: 5px;}
        .excel-menu-bar span { padding: 5px 12px; cursor: pointer; }
        .excel-menu-bar span.active { background: #f3f2f1; color: ${COLOR_PRIMARY}; border-radius: 4px 4px 0 0; }
        .excel-ribbon { height: 50px; background: #f3f2f1; display: flex; align-items: center; padding: 0 10px; border-bottom: 1px solid #d4d4d4; }
        .ribbon-divider { height: 30px; width: 1px; background: #ccc; margin: 0 10px; }
        .font-settings select { height: 20px; font-size: 11px; border: 1px solid #ccc; }
        .font-actions { margin-top: 2px; font-size: 12px; }
        .font-actions * { margin-right: 5px; cursor: pointer; padding: 0 2px;}
        .excel-formula-bar { display: flex; align-items: center; padding: 4px; background: white; }
        .name-box { width: 40px; border-right: 1px solid #ccc; text-align: center; font-size: 11px; color: #333; margin-right: 8px;}
        .fx { color: #ccc; font-weight: bold; margin-right: 8px; font-style: italic; }

        /* 公式栏 DIV 样式 */
        #formula-bar-content {
            width: 100%; height: 20px; line-height: 20px; outline: none;
            font-family: 'DengXian'; font-size: 11pt; color: #333;
            overflow: hidden; white-space: nowrap;
        }
        #formula-bar-content a { color: #333; text-decoration: none; margin: 0 2px; }
        #formula-bar-content a:hover { text-decoration: underline; color: ${COLOR_PRIMARY}; }
        #formula-bar-content em { color: #999; font-style: normal; margin: 0 2px; }
        #formula-bar-content .nvhm {
            background: none !important; text-indent: 0 !important; width: auto !important;
            float: none !important; font-family: 'DengXian' !important;
        }

        .excel-col-headers { display: flex; background: #f3f2f1; border-bottom: 1px solid #d4d4d4; font-size: 11px; color: #666; text-align: center; height: 20px; line-height: 20px;}
        .excel-col-headers div { border-right: 1px solid #d4d4d4; }
        .row-idx-blank { width: 35px; background: #e6e6e6; }

        /* === 底部 Sheet 栏样式 === */
        #excel-sheet-bar-container { display: none; }
        body.excel-mode #excel-sheet-bar-container {
            display: flex; position: fixed; bottom: 22px; left: 0; width: 100%; height: 30px;
            background: #f3f2f1; border-top: 1px solid #d4d4d4; z-index: 10000; align-items: center; padding-left: 5px;
        }
        .sheet-nav-arrows span { color: #999; padding: 0 5px; cursor: pointer; font-size: 12px; }
        .sheet-nav-arrows span:hover { color: #333; }

        #excel-sheets-scroll {
            display: flex; overflow-x: auto; margin-left: 10px; scrollbar-width: none;
        }
        #excel-sheets-scroll::-webkit-scrollbar { display: none; }

        .sheet-tab {
            padding: 4px 15px; margin-right: 1px; font-size: 12px; cursor: pointer; white-space: nowrap;
            color: ${COLOR_TEXT}; text-decoration: none !important; border-right: 1px solid #d4d4d4;
        }
        .sheet-tab:hover { background: #e1e1e1; }
        .sheet-tab.active {
            background: #fff; color: ${COLOR_PRIMARY}; font-weight: bold; border-bottom: 2px solid #fff; position: relative; top: 1px;
        }
        .sheet-add-btn { margin-left: 10px; color: #666; cursor: pointer; font-size: 16px; width: 20px; text-align: center;}

        /* 底部就绪状态栏 */
        #excel-footer-bar { display: none; }
        body.excel-mode #excel-footer-bar {
            display: block; position: fixed; bottom: 0; left: 0; width: 100%; height: 22px;
            background: #f3f2f1; border-top: 1px solid #d4d4d4; color: #666; font-size: 11px;
            line-height: 22px; padding-left: 10px; z-index: 10000;
        }
    `;
    GM_addStyle(css);

    // ==========================================
    // 3. JS 逻辑
    // ==========================================
    const btn = document.createElement('div');
    btn.id = 'excel-toggle-btn';
    btn.innerHTML = isWorkMode ? '退出摸鱼' : '摸鱼模式';
    btn.title = 'Ctrl+Shift+X 切换模式';
    btn.addEventListener('click', toggleMode);
    document.body.appendChild(btn);

    // 全局图片切换按钮 (移植自 NGA, 全状态绿色融入 Excel 顶部)
    const imgBtn = document.createElement('div');
    imgBtn.id = 'excel-img-toggle-btn';
    imgBtn.innerHTML = '🖼️ 全部显示';
    imgBtn.title = '一键显示/隐藏当前帖子所有图片';
    imgBtn.addEventListener('click', toggleAllImages);
    document.body.appendChild(imgBtn);

    document.addEventListener('keydown', function(e) {
        if (e.ctrlKey && e.shiftKey && e.key.toUpperCase() === 'X') {
             e.preventDefault();
             toggleMode();
        }
        // Ctrl+Shift+R 手动重新伪装 (AJAX 翻页/快速回复后兜底)
        if (e.ctrlKey && e.shiftKey && e.key.toUpperCase() === 'R') {
             e.preventDefault();
             if (isWorkMode) reapplyExcel();
        }
    });

    if (isWorkMode) {
        enableExcel();
    }

    function toggleMode() {
        isWorkMode = !isWorkMode;
        localStorage.setItem('right_excel_mode', isWorkMode);
        btn.innerHTML = isWorkMode ? '退出摸鱼' : '摸鱼模式';
        if (isWorkMode) enableExcel();
        else disableExcel();
    }

    function enableExcel() {
        document.body.classList.add('excel-mode');
        document.title = "2026_Notes.xlsx - Excel";

        forceLinksToSelf();
        initBreadcrumb();
        initSheetPagination();
        updateFormulaBar();
        initImageHider();
        setupMutationObserver();
    }

    function disableExcel() {
        document.body.classList.remove('excel-mode');
        document.title = "恩山无线论坛";
    }

    function forceLinksToSelf() {
        const links = document.querySelectorAll('a.xst, a.s, #ct a[target="_blank"]');
        links.forEach(a => {
            if (a.target === '_blank') {
                a.removeAttribute('target');
                a.target = '_self';
            }
        });
    }

    // === 核心功能1：带链接的面包屑导航 ===
    function initBreadcrumb() {
        const pt = document.getElementById('pt');
        const formulaContent = document.getElementById('formula-bar-content');

        if (pt && formulaContent) {
            // 恩山 X3.5: #pt 内的 .z 仍存在, 但部分版块有多个 .z, 取第一个
            const firstZ = pt.querySelector('.z');
            if (!firstZ) return;
            const clone = firstZ.cloneNode(true);

            const homeLink = clone.querySelector('.nvhm');
            if (homeLink) {
                homeLink.innerText = "恩山无线论坛";
            }

            formulaContent.innerHTML = clone.innerHTML;
            formulaContent.dataset.defaultHtml = clone.innerHTML;

            const links = formulaContent.querySelectorAll('a');
            links.forEach(a => a.target = "_self");
        }
    }

    // === 核心功能2：Sheet 翻页 ===
    function initSheetPagination() {
        const sheetContainer = document.getElementById('excel-sheets-scroll');
        sheetContainer.innerHTML = '';

        // X3.5 适配: 优先级 #pgt (顶部/底部翻页器都有 .pg, X3.5 顶部也有 pgt) -> .pg
        // 原 CHH 脚本的 #fd_page_bottom 在 X3.5 不存在, 已删除
        const pager = document.querySelector('.pg');

        if (pager) {
            const elements = pager.querySelectorAll('a, strong, label');

            elements.forEach(el => {
                if (el.tagName === 'LABEL') return;

                const sheetTab = document.createElement(el.tagName === 'A' ? 'a' : 'div');
                sheetTab.className = 'sheet-tab';

                let text = el.innerText;
                if (el.classList.contains('prev')) text = '◀ 上一页';
                if (el.classList.contains('nxt')) text = '下一页 ▶';
                if (text.includes('...')) text = '...';

                sheetTab.innerText = text;

                if (el.tagName === 'STRONG') {
                    sheetTab.classList.add('active');
                } else {
                    sheetTab.href = el.href;
                    sheetTab.target = '_self';
                }
                sheetContainer.appendChild(sheetTab);
            });
        } else {
            const sheet1 = document.createElement('div');
            sheet1.className = 'sheet-tab active';
            sheet1.innerText = 'Sheet1';
            sheetContainer.appendChild(sheet1);
        }
    }

    function updateFormulaBar() {
        const container = document.getElementById('formula-bar-content');

        document.addEventListener('mouseover', function(e) {
            if (!isWorkMode) return;
            let text = '';
            let target = e.target;

            if (target.tagName === 'A' && (target.closest('#threadlisttableid') || target.closest('.plhin'))) text = target.innerText;
            else if (target.tagName === 'TD' || target.tagName === 'TH') text = target.innerText;

            if (text && text.trim() !== "") {
                container.innerText = text.trim();
            }
        });

        document.addEventListener('mouseout', function(e) {
            if (!isWorkMode) return;

            if (!e.relatedTarget || (!e.relatedTarget.closest('#threadlisttableid') && !e.relatedTarget.closest('.plhin'))) {
                const defaultHtml = container.dataset.defaultHtml;
                if (defaultHtml) {
                    container.innerHTML = defaultHtml;
                    container.querySelectorAll('a').forEach(a => a.target = "_self");
                }
            }
        });
    }

    // ==========================================
    // 4. 图片隐藏 (默认隐藏, 全局按钮全状态绿色)
    //    选择器适配: 恩山 X3.5 无 img.zoom, 用 .t_f img 兜底
    //    .t_f 容器天然隔离了头像 (在 .pls 里) / UI 图标 (在 #hd #nv 等), 不会出现误隐藏
    // ==========================================
    function initImageHider() {
        // 选择 .t_f 里所有 img (X3.5 lazyload 也在这里)
        // 用 data-hld-injected 防止重复处理
        const images = document.querySelectorAll('.t_f img:not([data-hld-injected])');

        images.forEach(img => {
            img.dataset.hldInjected = '1';
            img.classList.add('hld__img-hidden');

            const perImgBtn = document.createElement('button');
            perImgBtn.className = 'excel-img-toggle';
            perImgBtn.type = 'button';
            perImgBtn.textContent = '📷 显示图片';
            perImgBtn.addEventListener('click', function() {
                const isHidden = img.classList.contains('hld__img-hidden');
                if (isHidden) {
                    img.classList.remove('hld__img-hidden');
                    perImgBtn.textContent = '🚫 隐藏图片';
                    perImgBtn.classList.add('shown');
                } else {
                    img.classList.add('hld__img-hidden');
                    perImgBtn.textContent = '📷 显示图片';
                    perImgBtn.classList.remove('shown');
                }
                updateImgToggleBtn();
            });
            img.parentNode.insertBefore(perImgBtn, img.nextSibling);
        });

        updateImgToggleBtn();
    }

    function toggleAllImages() {
        // 找所有在 .t_f 里的图片 (根据注入过的标记, 避免误伤非内容图)
        const allPostImages = document.querySelectorAll('.t_f img[data-hld-injected]');
        const hiddenImages  = document.querySelectorAll('.t_f img.hld__img-hidden');
        const allBtns       = document.querySelectorAll('.excel-img-toggle');

        const isShowingAll = hiddenImages.length === 0; // 当前全显示 → 下一步全隐藏

        if (isShowingAll && allPostImages.length > 0) {
            // 当前显示 → 全部隐藏
            allPostImages.forEach(img => img.classList.add('hld__img-hidden'));
            allBtns.forEach(b => {
                b.textContent = '📷 显示图片';
                b.classList.remove('shown');
            });
        } else {
            // 当前有隐藏 → 全部显示
            allPostImages.forEach(img => img.classList.remove('hld__img-hidden'));
            allBtns.forEach(b => {
                b.textContent = '🚫 隐藏图片';
                b.classList.add('shown');
            });
        }
        updateImgToggleBtn();
    }

    function updateImgToggleBtn() {
        const btn = document.getElementById('excel-img-toggle-btn');
        if (!btn) return;
        const hiddenCount = document.querySelectorAll('.t_f img.hld__img-hidden').length;
        const totalCount  = document.querySelectorAll('.t_f img[data-hld-injected]').length;

        if (totalCount === 0) {
            // 当前页面没有需要处理的图片 (例如列表页)
            btn.innerHTML = '🖼️ 全部显示';
            return;
        }

        if (hiddenCount === 0) {
            // 全部显示 → 按钮提示 "全部隐藏" (全状态绿色, 不变色)
            btn.innerHTML = '🖼️ 全部隐藏';
        } else if (hiddenCount === totalCount) {
            // 全部隐藏 → 按钮提示 "全部显示"
            btn.innerHTML = '🖼️ 全部显示';
        } else {
            // 混合状态 → 显示进度
            btn.innerHTML = '🖼️ 显示 (' + (totalCount - hiddenCount) + '/' + totalCount + ')';
        }
    }

    // ==========================================
    // 5. 翻页 / AJAX 兼容 (双保险)
    // ==========================================
    let excelObserver = null;
    let excelDebounceTimer = null;

    function setupMutationObserver() {
        const targets = ['#postlist', '#threadlisttableid'];

        targets.forEach(sel => {
            const el = document.querySelector(sel);
            if (!el) return;

            if (!excelObserver) {
                excelObserver = new MutationObserver(() => {
                    if (excelDebounceTimer) clearTimeout(excelDebounceTimer);
                    excelDebounceTimer = setTimeout(() => {
                        if (isWorkMode) reapplyExcel();
                    }, 100);
                });
            }
            excelObserver.observe(el, { childList: true, subtree: true });
        });
    }

    function reapplyExcel() {
        forceLinksToSelf();
        initImageHider();
    }

    // pushState 翻页兜底
    window.addEventListener('popstate', () => {
        if (isWorkMode) setTimeout(reapplyExcel, 200);
    });
})();
