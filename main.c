/*
 * main.c —— C3 环境监测数据记录与统计分析（Win32 图形界面）
 *
 * 纯 C + Win32 API，不依赖任何第三方库；用 gcc(MinGW-w64) 即可编译。
 * 业务逻辑在 data.c（数据与工具）/ csv_import.c（导入）/ analysis.c（统计与导出），
 * 公共接口见 envmon.h，模块间共享声明见 core_internal.h。
 * 本文件只负责界面：左侧导航栏（功能列表：统计报表 / 记录明细 / 趋势图，下方是数据操作
 * 与手动录入表单）/ 右侧内容区（视图标题、筛选栏、统计报表与记录明细列表 ListView、
 * 趋势图 GDI 自绘、运行日志 Edit、底部状态行）。
 * 列表可点击列标题排序；明细视图选中记录后可修改（保存修改）或删除（删除选中）；
 * 筛选栏（站点 / 因子 / 关键字）同时作用于报表、明细和趋势图；CSV 可直接拖进窗口导入。
 */
#define UNICODE
#define _UNICODE
#define WIN32_LEAN_AND_MEAN

#include <windows.h>
#include <commctrl.h>
#include <commdlg.h>
#include <shellapi.h>
#include <stdio.h>
#include <stdarg.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

#include "envmon.h"
#include "core_internal.h"

#define APP_TITLE L"环境监测数据记录与统计分析系统"

enum {
    IDC_BTN_IMPORT = 1001,
    IDC_BTN_EXPORT,
    IDC_BTN_EXCEED,
    IDC_BTN_CLEAR,
    IDC_BTN_ADD,
    IDC_BTN_SAVE,
    IDC_BTN_DEL,
    IDC_LIST,
    IDC_LOG,
    IDC_STATUS,
    IDC_LBL_STATION,
    IDC_ED_STATION,
    IDC_LBL_TIME,
    IDC_ED_TIME,
    IDC_LBL_FACTOR,
    IDC_ED_FACTOR,
    IDC_LBL_VALUE,
    IDC_ED_VALUE,
    /* 左侧导航栏与右侧筛选栏 */
    IDC_NAV,
    IDC_LBL_BRAND,
    IDC_LBL_BRANDSUB,
    IDC_LBL_SEC_VIEW,
    IDC_LBL_SEC_DATA,
    IDC_LBL_SEC_EDIT,
    IDC_LBL_HINT,
    IDC_LBL_VIEWTITLE,
    IDC_LBL_VIEWDESC,
    IDC_LBL_FSTATION,
    IDC_CB_STATION,
    IDC_LBL_FFACTOR,
    IDC_CB_FACTOR,
    IDC_LBL_FKEY,
    IDC_ED_FKEY,
    IDC_BTN_CLEARFILTER,
    IDC_LBL_COUNT,
    IDC_LBL_LOGCAP,
    IDC_CHART,
    IDC_LBL_EMPTY,
    IDC_BTN_FULL,
    IDC_SEL_STATION,
    IDC_SEL_FACTOR,
    IDC_BTN_LIVE,
    IDC_BTN_LIVESTOP,
    IDC_LBL_SEC_LIVE
};

/* 定时器：实时演示按批推送（3 秒）与最新点脉冲动画 */
#define IDT_LIVE   1
#define IDT_PULSE  2

/* 三个主视图：统计报表 / 记录明细 / 趋势图（与左侧导航列表的 0/1/2 项对应） */
enum { VIEW_REPORT = 0, VIEW_DETAIL = 1, VIEW_CHART = 2, VIEW_RANK = 3 };

/* 全应用深色主题配色（与趋势看板一致，96dpi 下按 SC 缩放绘制，不随系统主题变化） */
#define COL_SIDEBAR_BG    RGB(12, 20, 36)
#define COL_CONTENT_BG    RGB(9, 14, 26)
#define COL_CARD          RGB(15, 25, 44)
#define COL_CARD_LINE     RGB(30, 45, 72)
#define COL_FIELD         RGB(19, 31, 54)
#define COL_LINE          RGB(26, 40, 64)
#define COL_NAV_SEL       RGB(37, 99, 235)
#define COL_NAV_HOT       RGB(21, 35, 60)
#define COL_NAV_TEXT      RGB(226, 234, 248)
#define COL_NAV_SUB       RGB(124, 140, 166)
#define COL_ACCENT        RGB(56, 189, 248)
#define COL_PRIMARY       RGB(37, 120, 235)
#define COL_PRIMARY_HOT   RGB(56, 140, 250)
#define COL_PRIMARY_DOWN  RGB(29, 100, 205)
#define COL_BTN_BG        RGB(16, 26, 46)
#define COL_BTN_BORDER    RGB(38, 56, 88)
#define COL_BTN_HOT       RGB(22, 36, 62)
#define COL_BTN_DOWN      RGB(28, 46, 78)
#define COL_TEXT_DARK     RGB(232, 240, 252)
#define COL_TEXT_GRAY     RGB(142, 158, 184)
#define COL_TEXT_MUTED    RGB(100, 116, 142)
#define COL_DANGER        RGB(248, 113, 113)
#define COL_GREEN         RGB(52, 211, 153)
#define COL_ROW_TEXT      RGB(214, 224, 240)
#define COL_ROW_EXCEED_BG RGB(38, 22, 34)
#define COL_ROW_EXCEED_FG RGB(255, 150, 150)

/* 自绘深色标题栏高度（逻辑像素） */
#define TITLE_H 40

#ifndef HDF_SORTUP
#define HDF_SORTUP   0x0400
#endif
#ifndef HDF_SORTDOWN
#define HDF_SORTDOWN 0x0200
#endif
#ifndef LVM_SETTOPINDEX
#define LVM_SETTOPINDEX (LVM_FIRST + 39)
#endif

/* ---------------- 全局状态 ---------------- */
static HINSTANCE g_inst;
static HWND  g_hwnd, g_list, g_log, g_status, g_chart, g_nav, g_bigWnd;
static HWND  g_btnImport, g_btnExport, g_btnExceed, g_btnClear, g_btnLive, g_btnLiveStop;
static HWND  g_btnAdd, g_btnSave, g_btnDel, g_btnClearFilter, g_btnFull;
static HWND  g_lblStation, g_edStation, g_lblTime, g_edTime;
static HWND  g_lblFactor, g_edFactor, g_lblValue, g_edValue;
static HWND  g_lblFStation, g_cbStation, g_lblFFactor, g_cbFactor;
static HWND  g_selStation, g_selFactor;   /* 可见的自绘下拉框；原生 COMBOBOX 隐藏起来只当数据模型 */
static HWND  g_lblFKey, g_edKey, g_lblCount;
static HWND  g_lblBrand, g_lblBrandSub, g_lblSecView, g_lblSecData, g_lblSecLive, g_lblSecEdit, g_lblHint;
static HWND  g_lblViewTitle, g_lblViewDesc, g_lblLogCap, g_lblEmpty;
static HFONT g_font, g_fTitle, g_fBrand, g_fBold, g_fSmall, g_fChartTitle, g_fChartText;
static HBRUSH g_brSidebar, g_brContent, g_brCard, g_brField;
static HIMAGELIST g_rowImg;               /* 列表行高用的 1xN 占位图像列表 */
static RECT  g_cardList, g_cardLog;       /* 列表 / 日志卡片区域（逻辑坐标），主窗口 WM_PAINT 画底 */
static int   g_hasCards = 0;

/* 自绘下拉框的弹出列表 */
static HWND  g_selPop = NULL;
static int   g_popWhich = 0;              /* 0 站点，1 因子 */
static int   g_popN = 0, g_popSel = 0, g_popHot = -1, g_popTop = 0, g_popVisible = 0, g_popItemH = 0;
static wchar_t g_popItems[64][ENV_MAX_STATION];
static HWND  g_hotBtn = NULL;   /* 鼠标悬停的按钮（自绘按钮的悬停高亮） */
static int   g_navHot = -1;     /* 导航列表悬停项 */
static int   g_titleHot = 0;    /* 标题栏按钮悬停：1 最小化 2 最大化 3 关闭 */
static RECT  g_rMinP, g_rMaxP, g_rCloseP;   /* 标题栏三个按钮的物理坐标 */
static int   g_dpi = 96;        /* 系统 DPI：96=100%，120=125%，144=150% */

/* 逻辑像素（按 96dpi 设计）转物理像素，高 DPI 下界面整体等比放大 */
static int SC(int v)
{
    return MulDiv(v, g_dpi, 96);
}

/* 图表交互状态：悬停点与顶部按钮的命中区域（客户区坐标） */
typedef struct {
    POINT xy[512];      /* 各数据点在窗口里的坐标（最多记前 512 个，用于悬停命中） */
    int   n;
    int   hover;        /* 悬停点下标，-1 表示没有 */
    int   radius;       /* 命中半径（像素） */
    int   hasToggle;
    RECT  rLine, rBar, rExit;
} ChartHit;

static ChartHit g_hitMain, g_hitBig;

static EnvDataset g_ds;
static EnvIssues  g_issues;

/* 实时演示：g_liveSrc 是从 CSV 读入、尚未推送的数据；每 3 秒把同一时间戳的一批追加进 g_ds */
static EnvDataset g_liveSrc;
static int    g_liveState = 0;      /* 0 停止 / 1 运行 / 2 暂停 */
static size_t g_livePos = 0;        /* 已推送到 g_liveSrc 的下标 */
static int    g_liveBatch = 0, g_liveTotal = 0;
static int    g_liveLastCount = 0;  /* 最近一批新增条数 */
static int    g_livePulse = 0;      /* 最新点脉冲动画相位 0..3 */
static wchar_t g_liveFile[ENV_MAX_PATH];
static EnvStat   *g_stats = NULL;
static size_t     g_nstats = 0;

/* 当前视图：VIEW_REPORT / VIEW_DETAIL / VIEW_CHART */
static int g_view = VIEW_REPORT;
static int is_detail(void) { return g_view == VIEW_DETAIL; }
static int is_chart(void)  { return g_view == VIEW_CHART; }
static int is_rank(void)   { return g_view == VIEW_RANK; }

static int g_selRec = -1;      /* 明细中选中的记录下标（g_ds.data 中的位置），-1 未选 */
static int g_selStat = -1;     /* 报表中选中的分组下标（g_stats 中的位置），-1 未选 */
static int g_refreshing = 0;   /* 刷新列表期间忽略选择变化通知 */
static int g_sortCol = -1;     /* 排序列，-1 表示默认顺序 */
static int g_sortAsc = 1;
static size_t *g_order = NULL; /* 行号 → 数据下标（排序后的映射） */
static size_t g_orderN = 0, g_orderCap = 0;
static const EnvDataset *g_sortDs = NULL;
static const EnvStat *g_sortStats = NULL;
static int g_sortView = 0;

/* 筛选条件：空串表示“全部” */
static wchar_t g_fStation[ENV_MAX_STATION];
static wchar_t g_fFactor[ENV_MAX_FACTOR];
static wchar_t g_fKey[64];

static void init_list_columns(void);
static void refresh_list(void);
static void update_filter_count(void);
static void update_view_header(void);
static void update_edit_buttons(void);
static void update_empty_hint(void);
static void on_live_button(HWND hwnd);
static void on_live_stop(HWND hwnd);
static int  live_begin(HWND hwnd, const wchar_t *path, int ask);
static void live_update_ui(void);
static void live_push_batch(void);
static void do_import(HWND hwnd, const wchar_t **paths, int nfiles);
static LRESULT CALLBACK chart_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp);
static void open_big_chart(void);
static void update_select_labels(void);
static void open_select_popup(int which);
static LRESULT CALLBACK select_pop_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp);
static void round_child(HWND h, int radius);
static void disable_theme(HWND h);
static LRESULT CALLBACK header_paint_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref);

/* 往日志框追加文本（只读 Edit 需要先解除只读才能用 EM_REPLACESEL 插入） */
static void log_printf(const wchar_t *fmt, ...)
{
    if (!g_log) return;
    wchar_t buf[4096];
    va_list ap;
    va_start(ap, fmt);
    vswprintf(buf, 4096, fmt, ap);
    buf[4095] = 0;
    va_end(ap);

    int len = GetWindowTextLengthW(g_log);
    SendMessageW(g_log, EM_SETREADONLY, FALSE, 0);
    SendMessageW(g_log, EM_SETSEL, (WPARAM)len, (LPARAM)len);
    SendMessageW(g_log, EM_REPLACESEL, FALSE, (LPARAM)buf);
    SendMessageW(g_log, EM_SETREADONLY, TRUE, 0);
    SendMessageW(g_log, EM_SCROLLCARET, 0, 0);
}

static void show_help_text(void)
{
    log_printf(L"使用说明：\r\n");
    log_printf(L"1. 点击【导入 CSV...】可一次选择多个文件（按住 Ctrl / Shift 多选），也可以把 CSV 文件直接拖进窗口；每个文件的第一行必须是表头。\r\n");
    log_printf(L"2. 必需列：站点、时间、因子、数值。列名支持常见别名：监测点/日期/监测因子/浓度 等，列顺序不限，多余的列自动忽略。\r\n");
    log_printf(L"3. 文件编码自动识别：UTF-8（带或不带 BOM）、UTF-16、GBK（Excel 另存为 CSV 的默认编码）。\r\n");
    log_printf(L"4. 缺列会弹窗说明缺哪一列；某一行列数不足、数值非法、为空等情况会在日志里给出具体行号并跳过，不中断、不崩溃。\r\n");
    log_printf(L"5. 超标依据 GB 3095-2026 二级标准过渡阶段限值（日平均）：PM2.5 60、PM10 120、SO2 150、NO2 80、NOx 100、TSP 300、O3 160、CO 4；单条数值 > 限值计 1 次超标，不在表内的因子标注“无标准”。\r\n");
    log_printf(L"6. 【导出统计报表】【导出超标明细】生成 UTF-8 带 BOM 的 CSV，Excel 可直接打开；导出始终包含全部数据，不受筛选影响。\r\n");
    log_printf(L"7. 左侧【功能】列表切换视图：【统计报表】按站点 + 因子分组汇总；【记录明细】逐条显示，选中一行会把内容带入左下录入栏，改完点【保存修改】或点【删除选中】（有确认，不写回原文件）；两种列表都可点击列标题排序。\r\n");
    log_printf(L"11. 【站点排名】：按站点汇总记录数、参与判定的记录数、超标次数、达标率、最差因子和峰值，默认超标多的排前面；无标准因子（如噪声）不计入判定数。\r\n\r\n");
    log_printf(L"8. 右侧筛选栏：按站点、因子下拉或关键字过滤，统计报表、记录明细和趋势图联动；点【清除筛选】恢复全部。\r\n");
    log_printf(L"9. 【趋势图】：深色看板展示当前站点 + 因子的时间趋势（红色虚线为限值、红点为超标点），顶部可切换【折线】【柱状】，鼠标悬停数据点看详情；点【全屏展示】或双击图表进入大屏模式（Esc 退出）。在筛选栏换站点或因子即可切换曲线。\r\n");
    log_printf(L"10. 【实时演示】：选一个 CSV（如 data\\realtime_stream.csv）后，程序每 3 秒把同一时间戳的一批记录推送进数据集，报表、明细和趋势看板同步刷新（KPI、曲线、状态行实时变化）；可随时【暂停演示】/【继续演示】/【停止】。\r\n\r\n");
}

/* ---------------- 站点排名（按站点汇总） ---------------- */

typedef struct {
    wchar_t station[ENV_MAX_STATION];
    size_t  n;                          /* 记录数 */
    size_t  judged;                     /* 有标准限值、参与判定的记录数 */
    size_t  exceed;                     /* 超标次数 */
    double  peak;                       /* 该站点出现过的最大数值 */
    wchar_t worst[ENV_MAX_FACTOR];      /* 超标次数最多的因子 */
    size_t  worstEx;
    wchar_t fac[12][ENV_MAX_FACTOR];    /* 各因子超标次数，最多记 12 类 */
    size_t  facEx[12];
    int     nfac;
    int     rank;                       /* 按超标次数降序的名次，从 1 开始 */
} RankRow;

static RankRow *g_rank = NULL;
static size_t   g_nrank = 0, g_rankCap = 0;
static size_t  *g_rankOrder = NULL;     /* 行号 → g_rank 下标 */
static size_t   g_rankOrderN = 0;
static int      g_rankSortCol = 4;      /* 默认按“超标次数” */
static int      g_rankSortAsc = 0;      /* 降序：超标多的排前面 */
static size_t   g_nstations = 0;        /* 全部数据里的站点数（导航项上的计数） */

/* ---------------- 筛选与趋势图目标 ---------------- */

/* 不区分大小写的子串查找（ASCII 忽略大小写，中文不受影响） */
static int wcs_contains_i(const wchar_t *hay, const wchar_t *needle)
{
    if (!needle || !needle[0]) return 1;
    size_t nl = wcslen(needle);
    for (const wchar_t *p = hay; *p; p++) {
        if (_wcsnicmp(p, needle, nl) == 0) return 1;
    }
    return 0;
}

static int pass_filter_rec(const EnvRecord *r)
{
    if (g_fStation[0] && wcscmp(r->station, g_fStation) != 0) return 0;
    if (g_fFactor[0] && wcscmp(r->factor, g_fFactor) != 0) return 0;
    if (g_fKey[0]) {
        if (!wcs_contains_i(r->station, g_fKey) && !wcs_contains_i(r->factor, g_fKey) &&
            !wcs_contains_i(r->datetime, g_fKey) && !wcs_contains_i(r->src_file, g_fKey))
            return 0;
    }
    return 1;
}

static int pass_filter_stat(const EnvStat *s)
{
    if (g_fStation[0] && wcscmp(s->station, g_fStation) != 0) return 0;
    if (g_fFactor[0] && wcscmp(s->factor, g_fFactor) != 0) return 0;
    if (g_fKey[0]) {
        if (!wcs_contains_i(s->station, g_fKey) && !wcs_contains_i(s->factor, g_fKey)) return 0;
    }
    return 1;
}

/* 按超标次数降序（相同则按站点名）定名次 */
static int cmp_rank_exceed(const void *pa, const void *pb)
{
    const RankRow *a = &g_rank[*(const size_t *)pa];
    const RankRow *b = &g_rank[*(const size_t *)pb];
    if (a->exceed != b->exceed) return a->exceed > b->exceed ? -1 : 1;
    return wcscmp(a->station, b->station);
}

/* 按当前排序列比较（g_rankSortCol / g_rankSortAsc），名次相同则按名次兜底 */
static int cmp_rank(const void *pa, const void *pb)
{
    const RankRow *a = &g_rank[*(const size_t *)pa];
    const RankRow *b = &g_rank[*(const size_t *)pb];
    int c = 0;
    switch (g_rankSortCol) {
    case 0: c = (a->rank > b->rank) - (a->rank < b->rank); break;
    case 1: c = wcscmp(a->station, b->station); break;
    case 2: c = (a->n > b->n) - (a->n < b->n); break;
    case 3: c = (a->judged > b->judged) - (a->judged < b->judged); break;
    case 4: c = (a->exceed > b->exceed) - (a->exceed < b->exceed); break;
    case 5: {
        double ra = a->judged ? (double)(a->judged - a->exceed) / (double)a->judged : -1.0;
        double rb = b->judged ? (double)(b->judged - b->exceed) / (double)b->judged : -1.0;
        c = (ra > rb) - (ra < rb);
        break;
    }
    case 6: c = wcscmp(a->worst, b->worst); break;
    case 7: c = (a->peak > b->peak) - (a->peak < b->peak); break;
    default: break;
    }
    if (c == 0) return (a->rank > b->rank) - (a->rank < b->rank);   /* 并列时按名次升序，不随升降序翻转 */
    return g_rankSortAsc ? c : -c;
}

/* 按当前筛选条件重算站点排名，并排好显示顺序 */
static void compute_rank(void)
{
    g_nrank = 0;
    for (size_t i = 0; i < g_ds.count; i++) {
        const EnvRecord *r = &g_ds.data[i];
        if (!pass_filter_rec(r)) continue;

        RankRow *row = NULL;
        for (size_t k = 0; k < g_nrank; k++) {
            if (wcscmp(g_rank[k].station, r->station) == 0) { row = &g_rank[k]; break; }
        }
        if (!row) {
            if (g_nrank == g_rankCap) {
                size_t nc = g_rankCap ? g_rankCap * 2 : 16;
                RankRow *np = (RankRow *)realloc(g_rank, nc * sizeof(RankRow));
                if (!np) break;
                g_rank = np;
                g_rankCap = nc;
            }
            row = &g_rank[g_nrank++];
            memset(row, 0, sizeof(*row));
            env_copy_w(row->station, ENV_MAX_STATION, r->station);
            row->peak = -1.0;
        }

        row->n++;
        if (r->value > row->peak) row->peak = r->value;

        double lim = env_limit_of(r->factor);
        if (lim < 0.0) continue;              /* 无标准因子不参与判定 */
        row->judged++;
        if (r->value <= lim) continue;
        row->exceed++;

        int fi = -1;
        for (int k = 0; k < row->nfac; k++) {
            if (wcscmp(row->fac[k], r->factor) == 0) { fi = k; break; }
        }
        if (fi < 0 && row->nfac < 12) {
            fi = row->nfac++;
            env_copy_w(row->fac[fi], ENV_MAX_FACTOR, r->factor);
        }
        if (fi >= 0) {
            row->facEx[fi]++;
            if (row->facEx[fi] > row->worstEx) {
                row->worstEx = row->facEx[fi];
                env_copy_w(row->worst, ENV_MAX_FACTOR, row->fac[fi]);
            }
        }
    }

    g_rankOrderN = g_nrank;
    if (g_rankOrderN == 0) return;
    size_t *ord = (size_t *)realloc(g_rankOrder, g_rankOrderN * sizeof(size_t));
    if (!ord) { g_rankOrderN = 0; return; }
    g_rankOrder = ord;
    for (size_t i = 0; i < g_nrank; i++) g_rankOrder[i] = i;
    qsort(g_rankOrder, g_nrank, sizeof(size_t), cmp_rank_exceed);
    for (size_t i = 0; i < g_nrank; i++) g_rank[g_rankOrder[i]].rank = (int)(i + 1);
    qsort(g_rankOrder, g_nrank, sizeof(size_t), cmp_rank);
}

/*
 * 趋势图画哪条曲线：优先看筛选栏（两个都选了就直接用；只选一个就取第一个符合的分组），
 * 其次看当前选中行（明细选中的记录 / 报表选中的分组），都没有就取第一个分组。
 */
static int chart_target(wchar_t *st, wchar_t *fc)
{
    if (st) st[0] = 0;
    if (fc) fc[0] = 0;
    if (g_fStation[0] && g_fFactor[0]) {
        env_copy_w(st, ENV_MAX_STATION, g_fStation);
        env_copy_w(fc, ENV_MAX_FACTOR, g_fFactor);
        return 1;
    }
    if (g_fStation[0] || g_fFactor[0]) {
        for (size_t i = 0; i < g_nstats; i++) {
            if (!pass_filter_stat(&g_stats[i])) continue;
            env_copy_w(st, ENV_MAX_STATION, g_stats[i].station);
            env_copy_w(fc, ENV_MAX_FACTOR, g_stats[i].factor);
            return 1;
        }
        return 0;
    }
    if (g_selRec >= 0 && (size_t)g_selRec < g_ds.count) {
        env_copy_w(st, ENV_MAX_STATION, g_ds.data[g_selRec].station);
        env_copy_w(fc, ENV_MAX_FACTOR, g_ds.data[g_selRec].factor);
        return 1;
    }
    if (g_selStat >= 0 && (size_t)g_selStat < g_nstats) {
        env_copy_w(st, ENV_MAX_STATION, g_stats[g_selStat].station);
        env_copy_w(fc, ENV_MAX_FACTOR, g_stats[g_selStat].factor);
        return 1;
    }
    for (size_t i = 0; i < g_nstats; i++) {     /* 关键字筛选命中的第一个分组 */
        if (!pass_filter_stat(&g_stats[i])) continue;
        env_copy_w(st, ENV_MAX_STATION, g_stats[i].station);
        env_copy_w(fc, ENV_MAX_FACTOR, g_stats[i].factor);
        return 1;
    }
    if (g_nstats > 0) {
        env_copy_w(st, ENV_MAX_STATION, g_stats[0].station);
        env_copy_w(fc, ENV_MAX_FACTOR, g_stats[0].factor);
        return 1;
    }
    return 0;
}

/* ---------------- 报表 / 明细列表 ---------------- */

static void list_set(int row, int sub, const wchar_t *text)
{
    ListView_SetItemText(g_list, row, sub, (LPWSTR)text);
}

static int cmp_double(double a, double b)
{
    return (a > b) - (a < b);
}

/* 排序用的状态序号：无标准=0，达标=1，超标=2 */
static int detail_status_rank(const EnvRecord *r)
{
    double lim = env_limit_of(r->factor);
    if (lim < 0.0) return 0;
    return r->value > lim ? 2 : 1;
}

static int stat_status_rank(const EnvStat *s)
{
    if (s->limit < 0.0) return 0;
    return s->exceed > 0 ? 2 : 1;
}

/* qsort 比较函数（按 g_sortView / g_sortCol / g_sortAsc 取排序依据） */
static int cmp_order(const void *pa, const void *pb)
{
    size_t ia = *(const size_t *)pa, ib = *(const size_t *)pb;
    int c = 0;

    if (g_sortView == 1) {
        const EnvRecord *a = &g_sortDs->data[ia], *b = &g_sortDs->data[ib];
        switch (g_sortCol) {
        case 0: c = (ia > ib) - (ia < ib); break;               /* 序号 */
        case 1: c = wcscmp(a->station, b->station); break;
        case 2: c = wcscmp(a->datetime, b->datetime); break;
        case 3: c = wcscmp(a->factor, b->factor); break;
        case 4: c = cmp_double(a->value, b->value); break;
        case 5: {
            double la = env_limit_of(a->factor), lb = env_limit_of(b->factor);
            if (la < 0.0) la = -1.0;
            if (lb < 0.0) lb = -1.0;
            c = cmp_double(la, lb);
            break;
        }
        case 6:
            c = (detail_status_rank(a) > detail_status_rank(b)) -
                (detail_status_rank(a) < detail_status_rank(b));
            break;
        case 7:
            c = wcscmp(a->src_file, b->src_file);
            if (c == 0) c = (a->src_line > b->src_line) - (a->src_line < b->src_line);
            break;
        case 8: c = (a->src_line > b->src_line) - (a->src_line < b->src_line); break;
        default: break;
        }
    } else {
        const EnvStat *a = &g_sortStats[ia], *b = &g_sortStats[ib];
        switch (g_sortCol) {
        case 0: c = wcscmp(a->station, b->station); break;
        case 1: c = wcscmp(a->factor, b->factor); break;
        case 2: c = (a->n > b->n) - (a->n < b->n); break;
        case 3: c = cmp_double(a->mean, b->mean); break;
        case 4: c = cmp_double(a->max, b->max); break;
        case 5: c = cmp_double(a->min, b->min); break;
        case 6: {
            double la = a->limit < 0.0 ? -1.0 : a->limit;
            double lb = b->limit < 0.0 ? -1.0 : b->limit;
            c = cmp_double(la, lb);
            break;
        }
        case 7: c = (a->exceed > b->exceed) - (a->exceed < b->exceed); break;
        case 8:
            c = cmp_double((double)a->exceed / (double)a->n,
                           (double)b->exceed / (double)b->n);
            break;
        case 9:
            c = (stat_status_rank(a) > stat_status_rank(b)) -
                (stat_status_rank(a) < stat_status_rank(b));
            break;
        default: break;
        }
    }
    if (c == 0) c = (ia > ib) - (ia < ib);
    return g_sortAsc ? c : -c;
}

/* 生成 行号 → 数据下标 的映射：先按筛选条件过滤，再按当前排序列排序 */
static void build_order(size_t n)
{
    if (n > g_orderCap) {
        size_t nc = g_orderCap ? g_orderCap : 64;
        while (nc < n) nc *= 2;
        size_t *np = (size_t *)realloc(g_order, nc * sizeof(size_t));
        if (!np) { g_orderN = 0; return; }
        g_order = np;
        g_orderCap = nc;
    }
    g_orderN = 0;
    for (size_t i = 0; i < n; i++) {
        int keep = is_detail() ? pass_filter_rec(&g_ds.data[i]) : pass_filter_stat(&g_stats[i]);
        if (keep) g_order[g_orderN++] = i;
    }
    if (g_sortCol < 0 || g_orderN < 2) return;

    g_sortView = is_detail() ? 1 : 0;
    g_sortDs = &g_ds;
    g_sortStats = g_stats;
    qsort(g_order, g_orderN, sizeof(size_t), cmp_order);
}

/* 排序状态变化后重绘表头（排序三角由表头自绘负责） */
static void update_sort_arrow(void)
{
    if (!g_list) return;
    HWND hdr = ListView_GetHeader(g_list);
    if (hdr) InvalidateRect(hdr, NULL, FALSE);
}

/* 标题行右侧的计数提示：显示 X / Y 组（条），趋势图视图显示当前曲线 */
static void update_filter_count(void)
{
    if (!g_lblCount) return;
    wchar_t t[160];
    if (is_chart()) {
        wchar_t st[ENV_MAX_STATION], fc[ENV_MAX_FACTOR];
        if (chart_target(st, fc)) swprintf(t, 160, L"趋势：%ls · %ls", st, fc);
        else env_copy_w(t, 160, L"趋势：暂无数据");
    } else if (is_rank()) {
        swprintf(t, 160, L"显示 %u / %u 个站点", (unsigned)g_rankOrderN, (unsigned)g_nrank);
    } else if (is_detail()) {
        swprintf(t, 160, L"显示 %u / %u 条", (unsigned)g_orderN, (unsigned)g_ds.count);
    } else {
        swprintf(t, 160, L"显示 %u / %u 组", (unsigned)g_orderN, (unsigned)g_nstats);
    }
    t[159] = 0;
    SetWindowTextW(g_lblCount, t);
}

static void refresh_list(void)
{
    if (!g_list) return;
    g_refreshing = 1;

    /* 趋势图与列表共用同一块区域，按视图切换显示 */
    ShowWindow(g_list, is_chart() ? SW_HIDE : SW_SHOW);
    if (g_chart) ShowWindow(g_chart, is_chart() ? SW_SHOW : SW_HIDE);
    if (is_chart()) {
        g_hitMain.hover = -1;
        g_hitBig.hover = -1;
        update_filter_count();
        update_edit_buttons();
        g_refreshing = 0;
        if (g_chart) InvalidateRect(g_chart, NULL, FALSE);
        if (g_bigWnd) InvalidateRect(g_bigWnd, NULL, FALSE);
        if (g_nav) InvalidateRect(g_nav, NULL, FALSE);   /* 导航项上的计数与选中态跟着变 */
        update_empty_hint();
        return;
    }
    int topRow = ListView_GetTopIndex(g_list);
    ListView_DeleteAllItems(g_list);

    if (is_detail()) {
        /* 记录明细：序号 / 站点 / 时间 / 因子 / 数值 / 限值 / 状态 / 来源 / 行号 */
        build_order(g_ds.count);
        for (size_t row = 0; row < g_orderN; row++) {
            size_t i = g_order[row];
            const EnvRecord *r = &g_ds.data[i];
            wchar_t vNo[24], vVal[48], vLim[48], vLine[24];
            swprintf(vNo, 24, L"%u", (unsigned)(row + 1));

            double lim = env_limit_of(r->factor);
            const wchar_t *status;
            if (lim >= 0.0) {
                env_fmt_num(lim, vLim, 48);
                status = r->value > lim ? L"超标" : L"达标";
            } else {
                env_copy_w(vLim, 48, L"—");
                status = L"无标准";
            }
            env_fmt_num(r->value, vVal, 48);
            if (r->src_line > 0) swprintf(vLine, 24, L"%d", r->src_line);
            else env_copy_w(vLine, 24, L"—");

            LVITEMW it;
            memset(&it, 0, sizeof(it));
            it.mask = LVIF_TEXT;
            it.iItem = (int)row;
            it.pszText = vNo;
            int rr = ListView_InsertItem(g_list, &it);
            if (rr < 0) break;
            list_set(rr, 1, r->station);
            list_set(rr, 2, r->datetime);
            list_set(rr, 3, r->factor);
            list_set(rr, 4, vVal);
            list_set(rr, 5, vLim);
            list_set(rr, 6, status);
            list_set(rr, 7, r->src_file[0] ? r->src_file : L"手动录入");
            list_set(rr, 8, vLine);
        }
    } else if (is_rank()) {
        /* 站点排名：排名 / 站点 / 记录数 / 判定数 / 超标次数 / 达标率 / 最差因子 / 峰值 */
        compute_rank();
        g_sortCol = g_rankSortCol;
        g_sortAsc = g_rankSortAsc;
        for (size_t row = 0; row < g_rankOrderN; row++) {
            const RankRow *rk = &g_rank[g_rankOrder[row]];
            wchar_t vRank[24], vN[24], vJ[24], vEx[24], vRate[32], vPeak[48];
            swprintf(vRank, 24, L"%u", (unsigned)rk->rank);
            swprintf(vN, 24, L"%u", (unsigned)rk->n);
            swprintf(vJ, 24, L"%u", (unsigned)rk->judged);
            swprintf(vEx, 24, L"%u", (unsigned)rk->exceed);
            if (rk->judged > 0)
                swprintf(vRate, 32, L"%.1f%%",
                         100.0 * (double)(rk->judged - rk->exceed) / (double)rk->judged);
            else
                env_copy_w(vRate, 32, L"—");
            env_fmt_num(rk->peak, vPeak, 48);

            LVITEMW it;
            memset(&it, 0, sizeof(it));
            it.mask = LVIF_TEXT;
            it.iItem = (int)row;
            it.pszText = vRank;
            int rr = ListView_InsertItem(g_list, &it);
            if (rr < 0) break;
            list_set(rr, 1, rk->station);
            list_set(rr, 2, vN);
            list_set(rr, 3, vJ);
            list_set(rr, 4, vEx);
            list_set(rr, 5, vRate);
            list_set(rr, 6, rk->worst[0] ? rk->worst : L"—");
            list_set(rr, 7, vPeak);
        }
    } else {
        /* 分组统计报表：站点 / 因子 / 样本数 / 均值 / 峰值 / 最小值 / 限值 / 超标次数 / 超标率 / 状态 */
        build_order(g_nstats);
        for (size_t row = 0; row < g_orderN; row++) {
            size_t i = g_order[row];
            const EnvStat *st = &g_stats[i];
            wchar_t vMean[48], vMax[48], vMin[48], vLim[48], vEx[24], vRate[24], vN[24];
            env_fmt_num(st->mean, vMean, 48);
            env_fmt_num(st->max, vMax, 48);
            env_fmt_num(st->min, vMin, 48);
            swprintf(vN, 24, L"%u", (unsigned)st->n);

            const wchar_t *flag;
            if (st->limit >= 0.0) {
                env_fmt_num(st->limit, vLim, 48);
                swprintf(vEx, 24, L"%u", (unsigned)st->exceed);
                swprintf(vRate, 24, L"%.1f%%", 100.0 * (double)st->exceed / (double)st->n);
                flag = st->exceed > 0 ? L"超标" : L"达标";
            } else {
                env_copy_w(vLim, 48, L"—");
                env_copy_w(vEx, 24, L"—");
                env_copy_w(vRate, 24, L"—");
                flag = L"无标准";
            }

            LVITEMW it;
            memset(&it, 0, sizeof(it));
            it.mask = LVIF_TEXT;
            it.iItem = (int)row;
            it.pszText = (LPWSTR)st->station;
            int rr = ListView_InsertItem(g_list, &it);
            if (rr < 0) break;
            list_set(rr, 1, st->factor);
            list_set(rr, 2, vN);
            list_set(rr, 3, vMean);
            list_set(rr, 4, vMax);
            list_set(rr, 5, vMin);
            list_set(rr, 6, vLim);
            list_set(rr, 7, vEx);
            list_set(rr, 8, vRate);
            list_set(rr, 9, flag);
        }
    }

    if (topRow > 0 && g_orderN > 0) {
        if ((size_t)topRow >= g_orderN) topRow = (int)g_orderN - 1;
        SendMessageW(g_list, LVM_SETTOPINDEX, (WPARAM)topRow, 0);
    }

    g_refreshing = 0;
    update_sort_arrow();
    update_filter_count();
    update_edit_buttons();
    if (g_nav) InvalidateRect(g_nav, NULL, FALSE);   /* 导航项上的“8 组 / 10 条”跟着变 */
    update_empty_hint();
}

/* 列表为空时的居中引导：没数据提示怎么开始，被筛选清空提示怎么恢复 */
static wchar_t g_emptyText[512];

static void update_empty_hint(void)
{
    if (!g_lblEmpty) return;
    int show = 0;
    g_emptyText[0] = 0;
    if (!is_chart()) {
        if (g_ds.count == 0) {
            env_copy_w(g_emptyText, 512,
                L"还没有数据\r\n\r\n点击左侧【导入 CSV...】选择文件，或把 CSV 文件直接拖进窗口\r\n也可以在左下角填写站点 / 时间 / 因子 / 数值后点【添加记录】");
            show = 1;
        } else if ((is_rank() ? g_rankOrderN : g_orderN) == 0) {
            env_copy_w(g_emptyText, 512,
                L"没有符合当前筛选条件的记录\r\n\r\n调整上方的站点 / 因子下拉或关键字，或点【清除筛选】查看全部。");
            show = 1;
        }
    }
    ShowWindow(g_lblEmpty, show ? SW_SHOW : SW_HIDE);
    if (show) InvalidateRect(g_lblEmpty, NULL, TRUE);
}

/* 空列表提示窗口：白底 + 居中多行灰字（自己画才能真正的垂直居中） */
static LRESULT CALLBACK empty_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        HBRUSH bg = CreateSolidBrush(COL_CARD);
        FillRect(dc, &rc, bg);
        DeleteObject(bg);
        if (g_emptyText[0]) {
            HFONT old = (HFONT)SelectObject(dc, g_font);
            SetBkMode(dc, TRANSPARENT);
            SetTextColor(dc, RGB(150, 166, 192));
            int pad = SC(40);
            RECT calc = { 0, 0, rc.right - rc.left - 2 * pad, 0 };
            DrawTextW(dc, g_emptyText, -1, &calc, DT_CENTER | DT_WORDBREAK | DT_NOPREFIX | DT_CALCRECT);
            int th = calc.bottom - calc.top;
            int top = rc.top + ((rc.bottom - rc.top) - th) / 2;
            if (top < rc.top + SC(8)) top = rc.top + SC(8);
            RECT dr = { rc.left + pad, top, rc.right - pad, top + th };
            DrawTextW(dc, g_emptyText, -1, &dr, DT_CENTER | DT_WORDBREAK | DT_NOPREFIX);
            SelectObject(dc, old);
        }
        EndPaint(h, &ps);
        return 0;
    }
    case WM_ERASEBKGND:
        return 1;
    case WM_LBUTTONDOWN:
        SetFocus(g_hwnd);
        return 0;
    case WM_DROPFILES:
        SendMessageW(GetParent(h), WM_DROPFILES, wp, lp);
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

/* 把指定记录的内容填到录入栏 */
static void load_record_to_inputs(size_t idx)
{
    if (idx >= g_ds.count) return;
    const EnvRecord *r = &g_ds.data[idx];
    wchar_t v[48];
    env_fmt_num(r->value, v, 48);
    SetWindowTextW(g_edStation, r->station);
    SetWindowTextW(g_edTime, r->datetime);
    SetWindowTextW(g_edFactor, r->factor);
    SetWindowTextW(g_edValue, v);
}

/* 明细列表选中一行：记下记录下标并把内容带入录入栏 */
static void on_detail_selection(int row)
{
    if (!is_detail() || g_refreshing) return;
    if (row < 0 || (size_t)row >= g_orderN) return;
    size_t idx = g_order[row];
    if (idx >= g_ds.count) return;
    g_selRec = (int)idx;
    load_record_to_inputs(idx);
    update_edit_buttons();
}

/* 刷新（排序）后把选中状态恢复到 g_selRec 对应的行 */
static void restore_detail_selection(void)
{
    if (!is_detail() || g_selRec < 0) { update_edit_buttons(); return; }
    for (size_t row = 0; row < g_orderN; row++) {
        if (g_order[row] == (size_t)g_selRec) {
            g_refreshing = 1;
            ListView_SetItemState(g_list, (int)row, LVIS_SELECTED | LVIS_FOCUSED,
                                  LVIS_SELECTED | LVIS_FOCUSED);
            ListView_EnsureVisible(g_list, (int)row, FALSE);
            g_refreshing = 0;
            update_edit_buttons();
            return;
        }
    }
    g_selRec = -1;    /* 记录已不在列表里 */
    update_edit_buttons();
}

/* 刷新（排序）后把报表视图的选中状态恢复到 g_selStat 对应的行 */
static void restore_stat_selection(void)
{
    if (g_view != VIEW_REPORT || g_selStat < 0) return;
    for (size_t row = 0; row < g_orderN; row++) {
        if (g_order[row] == (size_t)g_selStat) {
            g_refreshing = 1;
            ListView_SetItemState(g_list, (int)row, LVIS_SELECTED | LVIS_FOCUSED,
                                  LVIS_SELECTED | LVIS_FOCUSED);
            ListView_EnsureVisible(g_list, (int)row, FALSE);
            g_refreshing = 0;
            return;
        }
    }
    g_selStat = -1;    /* 分组已不在列表里（被筛选掉或被重算掉） */
}

/* 点击列标题：同列再点切换升降序，换列则升序 */
static void on_column_click(int col)
{
    if (col < 0) return;
    if (is_rank()) {
        if (g_rankSortCol == col) g_rankSortAsc = !g_rankSortAsc;
        else { g_rankSortCol = col; g_rankSortAsc = 1; }
        refresh_list();
        return;
    }
    if (g_sortCol == col) g_sortAsc = !g_sortAsc;
    else { g_sortCol = col; g_sortAsc = 1; }
    refresh_list();
    restore_detail_selection();
    restore_stat_selection();
}

/* 左侧导航切换视图：0 统计报表 / 1 记录明细 / 2 趋势图 */
static void on_nav_changed(int sel)
{
    if (sel < 0 || sel > 3 || sel == g_view) return;
    int old = g_view;
    g_view = sel;
    /* 进趋势图时保留刚才选中的行（趋势图优先画这一组）；离开趋势图或切换列表类型时清空选择 */
    if (sel != VIEW_CHART) {
        g_selRec = -1;
        g_selStat = -1;
    }
    /* 三种列表的列结构不同，直接互换时复位排序；经趋势图中转时保留排序 */
    if (old != VIEW_CHART && sel != VIEW_CHART) {
        g_sortCol = -1;
        g_sortAsc = 1;
    }
    g_refreshing = 1;
    ListView_DeleteAllItems(g_list);
    g_refreshing = 0;
    init_list_columns();
    update_view_header();
    refresh_list();
    update_edit_buttons();
    if (sel == VIEW_CHART) {
        wchar_t st[ENV_MAX_STATION], fc[ENV_MAX_FACTOR];
        if (chart_target(st, fc)) {
            log_printf(L"【趋势图】显示 %ls · %ls 的时间趋势：红色虚线为限值，红点为超标点；可在筛选栏切换站点或因子，双击图表可全屏展示。\r\n", st, fc);
        } else {
            log_printf(L"【趋势图】还没有数据，导入 CSV 或手动添加记录后再查看。\r\n");
        }
    } else if (sel == VIEW_DETAIL) {
        log_printf(L"【视图】切换到记录明细（逐条显示，共 %u 条）：选中一行可修改或删除，点列标题可排序。\r\n",
                   (unsigned)g_ds.count);
    } else if (sel == VIEW_RANK) {
        log_printf(L"【视图】切换到站点排名：按站点汇总记录数、超标次数与达标率，默认超标多的排前面；点列标题可改排序。\r\n");
    } else {
        log_printf(L"【视图】回到统计报表（按站点 + 因子分组）。\r\n");
    }
}

/* 右侧标题行：视图名称 + 一句话说明 */
static void update_view_header(void)
{
    if (!g_lblViewTitle || !g_lblViewDesc) return;
    const wchar_t *title, *desc;
    if (is_chart()) {
        title = L"趋势图";
        desc = L"按站点与因子绘制时间趋势折线：红色虚线为限值，红点为超标点；用上方筛选切换曲线。";
    } else if (is_rank()) {
        title = L"站点排名";
        desc = L"按站点汇总记录数、超标次数与达标率，默认超标多的排前面；点列标题可改排序。";
    } else if (is_detail()) {
        title = L"记录明细";
        desc = L"逐条记录：点列标题可排序；选中一行会带入左侧录入栏，可修改或删除。";
    } else {
        title = L"统计报表";
        desc = L"按站点与监测因子分组汇总：点列标题可排序，选中一行后切到趋势图可查看该组曲线。";
    }
    SetWindowTextW(g_lblViewTitle, title);
    SetWindowTextW(g_lblViewDesc, desc);
    if (g_btnFull) ShowWindow(g_btnFull, is_chart() ? SW_SHOW : SW_HIDE);
    update_filter_count();
}

/* 保存修改 / 删除选中：只在记录明细里选中了一行时才可用，其余时候置灰 */
static void update_edit_buttons(void)
{
    if (!g_btnSave || !g_btnDel) return;
    BOOL can = (is_detail() && g_selRec >= 0 && (size_t)g_selRec < g_ds.count);
    if ((BOOL)IsWindowEnabled(g_btnSave) == can) return;
    EnableWindow(g_btnSave, can);
    EnableWindow(g_btnDel, can);
    InvalidateRect(g_btnSave, NULL, FALSE);
    InvalidateRect(g_btnDel, NULL, FALSE);
}

static void update_status(void)
{
    if (!g_status) return;
    int nsta = 0;
    wchar_t fac[64][ENV_MAX_FACTOR];
    int nfac = 0;
    unsigned ex = 0;

    for (size_t i = 0; i < g_nstats; i++) {
        const EnvStat *s = &g_stats[i];
        if (i == 0 || wcscmp(s->station, g_stats[i - 1].station) != 0) nsta++;
        int found = 0;
        for (int k = 0; k < nfac; k++) {
            if (wcscmp(fac[k], s->factor) == 0) { found = 1; break; }
        }
        if (!found && nfac < 64) env_copy_w(fac[nfac++], ENV_MAX_FACTOR, s->factor);
        if (s->limit >= 0.0) ex += (unsigned)s->exceed;
    }

    wchar_t t[384];
    swprintf(t, 384, L"有效记录 %u 条 ｜ 站点 %d 个 ｜ 因子 %d 类 ｜ 超标 %u 次",
             (unsigned)g_ds.count, nsta, nfac, ex);
    if (g_liveState != 0 && g_liveTotal > 0) {
        wchar_t live[96];
        swprintf(live, 96, L" ｜ 实时 %d/%d 批%ls", g_liveBatch, g_liveTotal,
                 g_liveState == 2 ? L"（已暂停）" : L"");
        live[95] = 0;
        env_str_append(t, 384, live);
    }
    t[383] = 0;
    SetWindowTextW(g_status, t);
}

static int cmp_wstr_ptr(const void *a, const void *b)
{
    return wcscmp((const wchar_t *)a, (const wchar_t *)b);
}

/* 重建筛选下拉框：收集数据集里出现过的站点 / 因子（去重排序），尽量保留原来的选择 */
static void fill_filter_combo(HWND cb, wchar_t *cur, int isStation)
{
    static wchar_t vals[256][ENV_MAX_STATION];
    int n = 0;
    for (size_t i = 0; i < g_ds.count && n < 256; i++) {
        const wchar_t *s = isStation ? g_ds.data[i].station : g_ds.data[i].factor;
        int found = 0;
        for (int k = 0; k < n; k++) {
            if (wcscmp(vals[k], s) == 0) { found = 1; break; }
        }
        if (!found) env_copy_w(vals[n++], ENV_MAX_STATION, s);
    }
    qsort(vals, (size_t)n, ENV_MAX_STATION * sizeof(wchar_t), cmp_wstr_ptr);

    wchar_t keep[ENV_MAX_STATION];
    env_copy_w(keep, ENV_MAX_STATION, cur);
    SendMessageW(cb, CB_RESETCONTENT, 0, 0);
    SendMessageW(cb, CB_ADDSTRING, 0, (LPARAM)L"全部");
    int sel = 0;
    for (int k = 0; k < n; k++) {
        SendMessageW(cb, CB_ADDSTRING, 0, (LPARAM)vals[k]);
        if (keep[0] && wcscmp(vals[k], keep) == 0) sel = k + 1;
    }
    SendMessageW(cb, CB_SETCURSEL, (WPARAM)sel, 0);
    if (sel == 0) cur[0] = 0;      /* 原来选的站点 / 因子已经不存在了，回到“全部” */
}

/* 筛选条件变化：下拉框和关键字统一在这里读回，然后刷新当前视图 */
static void on_filter_changed(void)
{
    if (g_refreshing) return;
    g_fStation[0] = 0;
    g_fFactor[0] = 0;
    int s1 = (int)SendMessageW(g_cbStation, CB_GETCURSEL, 0, 0);
    if (s1 > 0) {
        SendMessageW(g_cbStation, CB_GETLBTEXT, (WPARAM)s1, (LPARAM)g_fStation);
        g_fStation[ENV_MAX_STATION - 1] = 0;
    }
    int s2 = (int)SendMessageW(g_cbFactor, CB_GETCURSEL, 0, 0);
    if (s2 > 0) {
        SendMessageW(g_cbFactor, CB_GETLBTEXT, (WPARAM)s2, (LPARAM)g_fFactor);
        g_fFactor[ENV_MAX_FACTOR - 1] = 0;
    }
    wchar_t k[128];
    k[0] = 0;
    GetWindowTextW(g_edKey, k, 128);
    env_trim_to(g_fKey, 64, k);
    refresh_list();
}

static void on_clear_filter(void)
{
    g_refreshing = 1;
    SendMessageW(g_cbStation, CB_SETCURSEL, 0, 0);
    SendMessageW(g_cbFactor, CB_SETCURSEL, 0, 0);
    SetWindowTextW(g_edKey, L"");
    g_fStation[0] = 0;
    g_fFactor[0] = 0;
    g_fKey[0] = 0;
    g_refreshing = 0;
    update_select_labels();
    refresh_list();
}

static void recompute_and_refresh(void)
{
    if (g_stats) { env_free_stats(g_stats); g_stats = NULL; g_nstats = 0; }
    g_selStat = -1;
    g_nstats = env_compute_stats(&g_ds, &g_stats);
    g_nstations = 0;
    for (size_t i = 0; i < g_nstats; i++) {
        if (i == 0 || wcscmp(g_stats[i].station, g_stats[i - 1].station) != 0) g_nstations++;
    }
    if (g_cbStation && g_cbFactor) {
        g_refreshing = 1;
        fill_filter_combo(g_cbStation, g_fStation, 1);
        fill_filter_combo(g_cbFactor, g_fFactor, 0);
        g_refreshing = 0;
    }
    update_select_labels();
    refresh_list();
    update_status();
}

/* ---------------- 趋势图（GDI 自绘的深色大屏看板，不依赖第三方库） ---------------- */

typedef struct {
    const EnvRecord *r;
    wchar_t key[40];     /* 规整后的时间，用于排序和横轴标签 */
    size_t  idx;         /* 原始下标：时间相同时保持录入顺序 */
} ChartPt;

static int cmp_chart_pt(const void *a, const void *b)
{
    const ChartPt *x = (const ChartPt *)a, *y = (const ChartPt *)b;
    int c = wcscmp(x->key, y->key);
    if (c != 0) return c;
    return (x->idx > y->idx) - (x->idx < y->idx);
}

/* 把 x 归到 1 / 2 / 2.5 / 5 / 10 × 10^n 的“整齐”刻度 */
static double nice_step(double x)
{
    if (!(x > 0.0)) return 1.0;
    double e = 1.0;
    while (x >= 10.0) { x /= 10.0; e *= 10.0; }
    while (x < 1.0) { x *= 10.0; e /= 10.0; }
    double m = x <= 1.0 ? 1.0 : x <= 2.0 ? 2.0 : x <= 2.5 ? 2.5 : x <= 5.0 ? 5.0 : 10.0;
    return m * e;
}

static int  g_chartStyle = 0;   /* 0 折线图，1 柱状图 */

/* 深色看板配色 */
#define DK_BG_TOP     RGB(14, 25, 46)
#define DK_BG_BOT     RGB(8, 14, 28)
#define DK_PANEL      RGB(12, 21, 38)
#define DK_PANEL_LINE RGB(30, 45, 72)
#define DK_CARD       RGB(20, 32, 56)
#define DK_CARD_LINE  RGB(36, 52, 84)
#define DK_GRID       RGB(36, 54, 84)
#define DK_AXIS       RGB(62, 82, 116)
#define DK_TEXT       RGB(238, 244, 255)
#define DK_SUB        RGB(148, 163, 188)
#define DK_MUTED      RGB(102, 118, 144)
#define DK_CYAN       RGB(56, 200, 250)
#define DK_CYAN_SOFT  RGB(125, 211, 252)
#define DK_RED        RGB(255, 99, 99)
#define DK_RED_SOFT   RGB(255, 150, 150)
#define DK_AMBER      RGB(251, 191, 36)
#define DK_GREEN      RGB(52, 211, 153)

/* 设计单位：以 900x380 的图表窗口为 1 倍，按窗口大小整体缩放（大屏/全屏下字体与间距同步放大） */
#define CU(x) ((int)((x) * u + 0.5))

static COLORREF blend_col(COLORREF a, COLORREF b, double t)
{
    if (t < 0.0) t = 0.0;
    if (t > 1.0) t = 1.0;
    int ar = (int)GetRValue(a), ag = (int)GetGValue(a), ab = (int)GetBValue(a);
    int br = (int)GetRValue(b), bg = (int)GetGValue(b), bb = (int)GetBValue(b);
    return RGB((int)(ar + (br - ar) * t + 0.5),
               (int)(ag + (bg - ag) * t + 0.5),
               (int)(ab + (bb - ab) * t + 0.5));
}

static void chart_fill_rect(HDC dc, int x, int y, int w, int h, COLORREF col)
{
    if (w <= 0 || h <= 0) return;
    RECT r = { x, y, x + w, y + h };
    HBRUSH b = CreateSolidBrush(col);
    FillRect(dc, &r, b);
    DeleteObject(b);
}

static void chart_round_rect(HDC dc, RECT r, int radius, COLORREF fill, COLORREF border)
{
    HBRUSH b = CreateSolidBrush(fill);
    HPEN p = CreatePen(PS_SOLID, 1, border);
    HBRUSH ob = (HBRUSH)SelectObject(dc, b);
    HPEN op = (HPEN)SelectObject(dc, p);
    RoundRect(dc, r.left, r.top, r.right, r.bottom, radius, radius);
    SelectObject(dc, ob);
    SelectObject(dc, op);
    DeleteObject(b);
    DeleteObject(p);
}

/* 竖向渐变：分 72 条横带逐带填充，视觉上平滑且只依赖 GDI */
static void fill_vgrad(HDC dc, int x, int y, int w, int h, COLORREF top, COLORREF bot)
{
    if (w <= 0 || h <= 0) return;
    int bands = 72;
    if (h < bands) bands = h;
    for (int i = 0; i < bands; i++) {
        int ya = y + h * i / bands;
        int yb = y + h * (i + 1) / bands;
        if (yb <= ya) continue;
        double t = bands > 1 ? (double)i / (double)(bands - 1) : 0.0;
        HBRUSH b = CreateSolidBrush(blend_col(top, bot, t));
        RECT r = { x, ya, x + w, yb };
        FillRect(dc, &r, b);
        DeleteObject(b);
    }
}

/* 字体缓存：图表按尺寸缩放字号，同一 (px, 粗体) 只创建一次 */
typedef struct { int px; int bold; HFONT f; } ChartFontEnt;
static ChartFontEnt g_cfonts[48];

static HFONT chart_font_create(int px, int bold)
{
    if (px < 8) px = 8;
    return CreateFontW(-px, 0, 0, 0, bold ? FW_BOLD : FW_NORMAL, FALSE, FALSE, FALSE,
                       DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                       CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE, L"Microsoft YaHei UI");
}

static void chart_fonts_free(void)
{
    for (int i = 0; i < 48; i++) {
        if (g_cfonts[i].f) { DeleteObject(g_cfonts[i].f); g_cfonts[i].f = NULL; }
        g_cfonts[i].px = 0;
        g_cfonts[i].bold = 0;
    }
}

static HFONT chart_font_cached(int px, int bold)
{
    if (px < 8) px = 8;
    for (int i = 0; i < 48; i++)
        if (g_cfonts[i].f && g_cfonts[i].px == px && g_cfonts[i].bold == bold)
            return g_cfonts[i].f;
    for (int i = 0; i < 48; i++) {
        if (!g_cfonts[i].f) {
            HFONT f = chart_font_create(px, bold);
            if (!f) return g_font;
            g_cfonts[i].px = px;
            g_cfonts[i].bold = bold;
            g_cfonts[i].f = f;
            return f;
        }
    }
    chart_fonts_free();
    HFONT f = chart_font_create(px, bold);
    if (!f) return g_font;
    g_cfonts[0].px = px;
    g_cfonts[0].bold = bold;
    g_cfonts[0].f = f;
    return f;
}

static HPEN make_round_pen(COLORREF col, int width)
{
    LOGBRUSH lb;
    lb.lbStyle = BS_SOLID;
    lb.lbColor = col;
    lb.lbHatch = 0;
    return ExtCreatePen(PS_GEOMETRIC | PS_SOLID | PS_ENDCAP_ROUND | PS_JOIN_ROUND,
                        (DWORD)(width < 1 ? 1 : width), &lb, 0, NULL);
}

static HPEN make_dash_pen(COLORREF col, int width, int dash, int gap)
{
    LOGBRUSH lb;
    lb.lbStyle = BS_SOLID;
    lb.lbColor = col;
    lb.lbHatch = 0;
    DWORD style[2] = { (DWORD)(dash < 1 ? 1 : dash), (DWORD)(gap < 1 ? 1 : gap) };
    return ExtCreatePen(PS_GEOMETRIC | PS_USERSTYLE | PS_ENDCAP_FLAT,
                        (DWORD)(width < 1 ? 1 : width), &lb, 2, style);
}

/* 小胶囊按钮：折线 / 柱状 / 退出全屏 */
static void draw_pill(HDC dc, RECT r, int selected, const wchar_t *text, HFONT font)
{
    COLORREF fill = selected ? RGB(22, 86, 140) : RGB(18, 30, 52);
    COLORREF border = selected ? DK_CYAN : RGB(40, 56, 86);
    chart_round_rect(dc, r, r.bottom - r.top, fill, border);
    HFONT old = (HFONT)SelectObject(dc, font);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, selected ? DK_TEXT : DK_SUB);
    DrawTextW(dc, text, -1, &r, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, old);
}

/* Catmull-Rom 样条转成密集折线：让趋势线平滑，同时保留每个数据点的精确位置 */
static POINT *chart_smooth(const POINT *xy, size_t n, int yMin, int yMax, int *outM)
{
    *outM = 0;
    if (n < 2) return NULL;
    const int seg = 14;
    size_t total = (n - 1) * (size_t)seg + 1;
    POINT *p = (POINT *)malloc(total * sizeof(POINT));
    if (!p) return NULL;
    int m = 0;
    for (size_t i = 0; i + 1 < n; i++) {
        POINT p0 = xy[i > 0 ? i - 1 : 0];
        POINT p1 = xy[i];
        POINT p2 = xy[i + 1];
        POINT p3 = xy[i + 2 < n ? i + 2 : n - 1];
        for (int s = 0; s < seg; s++) {
            double t = (double)s / (double)seg, t2 = t * t, t3 = t2 * t;
            double x = 0.5 * (2.0 * p1.x + (-p0.x + p2.x) * t +
                              (2.0 * p0.x - 5.0 * p1.x + 4.0 * p2.x - p3.x) * t2 +
                              (-p0.x + 3.0 * p1.x - 3.0 * p2.x + p3.x) * t3);
            double y = 0.5 * (2.0 * p1.y + (-p0.y + p2.y) * t +
                              (2.0 * p0.y - 5.0 * p1.y + 4.0 * p2.y - p3.y) * t2 +
                              (-p0.y + 3.0 * p1.y - 3.0 * p2.y + p3.y) * t3);
            int yi = (int)(y + 0.5);
            if (yi < yMin) yi = yMin;
            if (yi > yMax) yi = yMax;
            p[m].x = (int)(x + 0.5);
            p[m].y = yi;
            m++;
        }
    }
    p[m++] = xy[n - 1];
    *outM = m;
    return p;
}

/* 曲线下方渐变面积：从曲线最高处向下淡到面板底色，36 条横带裁剪后整块填充 */
static void chart_area(HDC dc, const POINT *curve, int m, int x0, int x1, int y0, int y1)
{
    if (m < 2 || x1 <= x0 || y1 <= y0) return;
    int yTop = curve[0].y;
    for (int i = 1; i < m; i++)
        if (curve[i].y < yTop) yTop = curve[i].y;
    if (yTop < y0) yTop = y0;
    if (yTop >= y1) return;
    POINT *poly = (POINT *)malloc((size_t)(m + 2) * sizeof(POINT));
    if (!poly) return;
    memcpy(poly, curve, (size_t)m * sizeof(POINT));
    poly[m].x = curve[m - 1].x;
    poly[m].y = y1;
    poly[m + 1].x = curve[0].x;
    poly[m + 1].y = y1;
    const int bands = 36;
    for (int b = 0; b < bands; b++) {
        int ya = yTop + (y1 - yTop) * b / bands;
        int yb = yTop + (y1 - yTop) * (b + 1) / bands;
        if (yb <= ya) continue;
        double t = (double)b / (double)(bands - 1);
        COLORREF col = blend_col(RGB(24, 74, 102), DK_PANEL, t);
        int saved = SaveDC(dc);
        IntersectClipRect(dc, x0, ya, x1, yb);
        HBRUSH br = CreateSolidBrush(col);
        HBRUSH ob = (HBRUSH)SelectObject(dc, br);
        HPEN op = (HPEN)SelectObject(dc, GetStockObject(NULL_PEN));
        Polygon(dc, poly, m + 2);
        SelectObject(dc, ob);
        SelectObject(dc, op);
        DeleteObject(br);
        RestoreDC(dc, saved);
    }
    free(poly);
}

/* 柱状图：每根柱子用圆角区域裁剪出顶部圆角，内部竖向渐变；超标柱用红色渐变 */
static void chart_bars(HDC dc, const POINT *xy, const ChartPt *pts, size_t n, double lim,
                       int x0, int x1, int y0, int y1, double u, int radius)
{
    int plotW = x1 - x0;
    double slot = n > 0 ? (double)plotW / (double)n : 0.0;
    int bw = (int)(slot * 0.52);
    int maxbw = CU(46);
    if (bw > maxbw) bw = maxbw;
    int minbw = CU(3);
    if (bw < minbw) bw = minbw;
    int saved = SaveDC(dc);
    IntersectClipRect(dc, x0, y0, x1, y1);
    for (size_t i = 0; i < n; i++) {
        int bad = (lim >= 0.0 && pts[i].r->value > lim);
        int bx = xy[i].x - bw / 2;
        int top = xy[i].y;
        if (top > y1) top = y1;
        int h = y1 - top;
        if (h < 1) h = 1;
        int rad = radius;
        if (rad > bw / 2) rad = bw / 2;
        if (rad > h) rad = h;
        COLORREF cTop = bad ? RGB(255, 108, 108) : RGB(72, 204, 252);
        COLORREF cBot = bad ? RGB(116, 32, 46) : RGB(18, 72, 124);
        HRGN rg = CreateRoundRectRgn(bx, top, bx + bw + 1, y1 + rad + 1, rad * 2, rad * 2);
        int s2 = SaveDC(dc);
        ExtSelectClipRgn(dc, rg, RGN_AND);
        int bands = h < 16 ? h : 16;
        for (int b = 0; b < bands; b++) {
            int ya = top + h * b / bands;
            int yb = top + h * (b + 1) / bands;
            if (yb <= ya) continue;
            double t = bands > 1 ? (double)b / (double)(bands - 1) : 0.0;
            chart_fill_rect(dc, bx, ya, bw, yb - ya, blend_col(cTop, cBot, t));
        }
        RestoreDC(dc, s2);
        DeleteObject(rg);
    }
    RestoreDC(dc, saved);
}

/* 找出鼠标附近的数据点（在命中半径内取最近的一个） */
static int chart_nearest(const ChartHit *hit, int x, int y)
{
    if (!hit || hit->n <= 0) return -1;
    int best = -1;
    long bestD = (long)hit->radius * (long)hit->radius;
    for (int i = 0; i < hit->n; i++) {
        long dx = x - hit->xy[i].x, dy = y - hit->xy[i].y;
        long d = dx * dx + dy * dy;
        if (d <= bestD) { bestD = d; best = i; }
    }
    return best;
}

/* 空状态：圆形图标 + 迷你折线 + 两行提示 */
static void chart_empty(HDC dc, int W, int H, double u, const wchar_t *title, const wchar_t *sub)
{
    int cx = W / 2, cy = H / 2 - CU(20), r = CU(24);
    RECT cr = { cx - r, cy - r, cx + r, cy + r };
    chart_round_rect(dc, cr, r, RGB(18, 30, 52), RGB(42, 62, 96));
    HPEN p = make_round_pen(DK_CYAN, CU(2));
    HPEN op = (HPEN)SelectObject(dc, p);
    POINT pts[4] = {
        { cx - CU(12), cy + CU(6) }, { cx - CU(4), cy - CU(2) },
        { cx + CU(3), cy + CU(3) }, { cx + CU(12), cy - CU(8) }
    };
    Polyline(dc, pts, 4);
    SelectObject(dc, op);
    DeleteObject(p);

    HFONT ft = chart_font_cached(CU(17), 1);
    HFONT fs = chart_font_cached(CU(11), 0);
    SelectObject(dc, ft);
    SetTextColor(dc, DK_TEXT);
    RECT tr = { CU(20), cy + r + CU(16), W - CU(20), cy + r + CU(42) };
    DrawTextW(dc, title, -1, &tr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    SelectObject(dc, fs);
    SetTextColor(dc, DK_MUTED);
    RECT sr = { CU(20), cy + r + CU(42), W - CU(20), cy + r + CU(62) };
    DrawTextW(dc, sub, -1, &sr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
}

static void chart_draw(HDC dc, int W, int H, ChartHit *hit, int fullscreen)
{
    if (W < 160 || H < 120) return;
    if (hit) { hit->n = 0; hit->hasToggle = 0; }

    double uw = (double)W / 900.0, uh = (double)H / 380.0;
    double u = uw < uh ? uw : uh;
    if (u < 0.85) u = 0.85;
    if (u > 2.8) u = 2.8;

    /* 外底色 + 圆角深色渐变卡片（全屏时铺满整屏） */
    RECT all = { 0, 0, W, H };
    HBRUSH obg = CreateSolidBrush(COL_CONTENT_BG);
    FillRect(dc, &all, obg);
    DeleteObject(obg);
    int radius = fullscreen ? 0 : CU(12);
    if (radius > 0) {
        HRGN rg = CreateRoundRectRgn(0, 0, W + 1, H + 1, radius * 2, radius * 2);
        SelectClipRgn(dc, rg);
        fill_vgrad(dc, 0, 0, W, H, DK_BG_TOP, DK_BG_BOT);
        SelectClipRgn(dc, NULL);
        DeleteObject(rg);
        HPEN bp = CreatePen(PS_SOLID, 1, DK_PANEL_LINE);
        HPEN obp = (HPEN)SelectObject(dc, bp);
        HBRUSH obb = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
        RoundRect(dc, 0, 0, W, H, radius * 2, radius * 2);
        SelectObject(dc, obb);
        SelectObject(dc, obp);
        DeleteObject(bp);
    } else {
        fill_vgrad(dc, 0, 0, W, H, DK_BG_TOP, DK_BG_BOT);
    }
    SetBkMode(dc, TRANSPARENT);

    wchar_t st[ENV_MAX_STATION], fc[ENV_MAX_FACTOR];
    int ok = chart_target(st, fc);
    if (!ok) {
        chart_empty(dc, W, H, u, L"暂无趋势数据", L"导入 CSV 或手动添加记录后，这里会显示时间趋势看板");
        return;
    }

    /* 收集该站点 + 因子的全部记录 */
    size_t cap = 64, n = 0;
    ChartPt *pts = (ChartPt *)malloc(cap * sizeof(ChartPt));
    if (!pts) return;
    for (size_t i = 0; i < g_ds.count; i++) {
        const EnvRecord *r = &g_ds.data[i];
        if (wcscmp(r->station, st) != 0 || wcscmp(r->factor, fc) != 0) continue;
        if (n == cap) {
            cap *= 2;
            ChartPt *np = (ChartPt *)realloc(pts, cap * sizeof(ChartPt));
            if (!np) break;
            pts = np;
        }
        pts[n].r = r;
        env_normalize_time(r->datetime, pts[n].key, 40);
        pts[n].idx = i;
        n++;
    }
    if (n == 0) {
        wchar_t msg[200];
        swprintf(msg, 200, L"%ls · %ls 下没有记录", st, fc);
        msg[199] = 0;
        chart_empty(dc, W, H, u, msg, L"换一个站点或因子试试");
        free(pts);
        return;
    }
    qsort(pts, n, sizeof(ChartPt), cmp_chart_pt);

    /* 统计量：均值、峰值、最小值、超标次数 */
    double sum = 0.0, vmax = pts[0].r->value, vmin = vmax;
    double lim = env_limit_of(fc);
    size_t exc = 0;
    for (size_t i = 0; i < n; i++) {
        double v = pts[i].r->value;
        sum += v;
        if (v > vmax) vmax = v;
        if (v < vmin) vmin = v;
        if (lim >= 0.0 && v > lim) exc++;
    }
    double mean = sum / (double)n;

    wchar_t title[160], sub[220];
    swprintf(title, 160, L"%ls · %ls", st, fc);
    title[159] = 0;
    if (lim >= 0.0) {
        wchar_t ls[48];
        env_fmt_num(lim, ls, 48);
        swprintf(sub, 220, L"时间趋势 ｜ %u 条记录 ｜ 限值 %ls", (unsigned)n, ls);
    } else {
        swprintf(sub, 220, L"时间趋势 ｜ %u 条记录 ｜ 该因子无标准限值，不判定超标", (unsigned)n);
    }
    sub[219] = 0;

    HFONT fTitle = chart_font_cached(CU(20), 1);
    HFONT fSub = chart_font_cached(CU(11), 0);
    HFONT fCardL = chart_font_cached(CU(11), 0);
    HFONT fCardV = chart_font_cached(CU(19), 1);
    HFONT fAxis = chart_font_cached(CU(10), 0);
    HFONT fLab = chart_font_cached(CU(11), 1);
    HFONT fPill = chart_font_cached(CU(11), 0);
    HFONT fTipT = chart_font_cached(CU(11), 0);
    HFONT fTipV = chart_font_cached(CU(15), 1);

    int M = CU(16), topY = CU(13);

    /* ---- 标题行 ---- */
    RECT ab = { M, topY + CU(4), M + CU(4), topY + CU(26) };
    chart_round_rect(dc, ab, CU(2), DK_CYAN, DK_CYAN);
    int rightLimit = W - M - CU(128);
    if (fullscreen) rightLimit -= CU(102);
    SelectObject(dc, fTitle);
    SetTextColor(dc, DK_TEXT);
    RECT tr = { M + CU(12), topY, rightLimit, topY + CU(28) };
    DrawTextW(dc, title, -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    SelectObject(dc, fSub);
    int subX = M + CU(13);
    if (g_liveState != 0) {
        /* 实时状态：脉冲圆点 + “实时推送 12/120 批”，与后面的灰色副标题区分开 */
        int dx = subX + CU(5), dy = topY + CU(35);
        COLORREF lc = (g_liveState == 1) ? DK_RED : DK_AMBER;
        if (g_liveState == 1) {
            int phase = g_livePulse & 3;
            int pr = CU(4) + phase * CU(2);
            COLORREF rc2 = blend_col(DK_BG_TOP, lc, 0.62 - 0.14 * phase);
            HPEN rp = CreatePen(PS_SOLID, CU(1), rc2);
            HPEN orp = (HPEN)SelectObject(dc, rp);
            HBRUSH orb = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, dx - pr, dy - pr, dx + pr, dy + pr);
            SelectObject(dc, orb);
            SelectObject(dc, orp);
            DeleteObject(rp);
        }
        HBRUSH db = CreateSolidBrush(lc);
        HPEN dp = CreatePen(PS_SOLID, 1, lc);
        HBRUSH odb = (HBRUSH)SelectObject(dc, db);
        HPEN odp = (HPEN)SelectObject(dc, dp);
        int dr = CU(3);
        Ellipse(dc, dx - dr, dy - dr, dx + dr, dy + dr);
        SelectObject(dc, odb);
        SelectObject(dc, odp);
        DeleteObject(db);
        DeleteObject(dp);

        wchar_t lv[64];
        swprintf(lv, 64, L"%ls %d/%d 批", g_liveState == 1 ? L"实时推送" : L"已暂停", g_liveBatch, g_liveTotal);
        lv[63] = 0;
        SetTextColor(dc, (g_liveState == 1) ? DK_RED_SOFT : DK_AMBER);
        SIZE lvs;
        GetTextExtentPoint32W(dc, lv, (int)wcslen(lv), &lvs);
        RECT lr2 = { subX + CU(14), topY + CU(26), subX + CU(14) + lvs.cx + CU(6), topY + CU(44) };
        DrawTextW(dc, lv, -1, &lr2, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        subX += CU(14) + lvs.cx + CU(10);
        SetTextColor(dc, DK_SUB);
        RECT sep = { subX, topY + CU(26), subX + CU(16), topY + CU(44) };
        DrawTextW(dc, L"｜", -1, &sep, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        subX += CU(16);
    }
    SetTextColor(dc, DK_SUB);
    RECT sr = { subX, topY + CU(26), rightLimit, topY + CU(44) };
    DrawTextW(dc, sub, -1, &sr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

    /* ---- 右上角：折线 / 柱状切换（全屏时多一个“退出全屏”） ---- */
    int py = topY + CU(3), phPill = CU(25);
    int pr = W - M;
    if (fullscreen) {
        RECT re = { pr - CU(92), py, pr, py + phPill };
        draw_pill(dc, re, 0, L"退出全屏", fPill);
        if (hit) hit->rExit = re;
        pr -= CU(92) + CU(10);
    }
    int pillW = CU(52);
    RECT rb = { pr - pillW, py, pr, py + phPill };
    pr -= pillW + CU(6);
    RECT rl = { pr - pillW, py, pr, py + phPill };
    draw_pill(dc, rl, g_chartStyle == 0, L"折线", fPill);
    draw_pill(dc, rb, g_chartStyle == 1, L"柱状", fPill);
    if (hit) { hit->rLine = rl; hit->rBar = rb; hit->hasToggle = 1; }

    /* ---- KPI 指标卡 ---- */
    int ky = topY + CU(50), kh = CU(56), gap = CU(10);
    int cw = (W - 2 * M - 4 * gap) / 5;
    wchar_t kLab[5][20], kVal[5][48], num[48];
    COLORREF kCol[5];

    env_copy_w(kLab[0], 20, L"均值");
    swprintf(num, 48, L"%.1f", mean);
    {
        size_t nl = wcslen(num);
        if (nl >= 2 && num[nl - 2] == L'.' && num[nl - 1] == L'0') num[nl - 2] = 0;
    }
    env_copy_w(kVal[0], 48, num);
    kCol[0] = DK_CYAN_SOFT;

    env_copy_w(kLab[1], 20, L"峰值");
    env_fmt_num(vmax, num, 48);
    env_copy_w(kVal[1], 48, num);
    kCol[1] = (lim >= 0.0 && vmax > lim) ? DK_RED : DK_CYAN_SOFT;

    env_copy_w(kLab[2], 20, L"超标次数");
    if (lim >= 0.0) {
        swprintf(kVal[2], 48, L"%u", (unsigned)exc);
        kVal[2][47] = 0;
        kCol[2] = exc > 0 ? DK_RED : DK_GREEN;
    } else {
        env_copy_w(kVal[2], 48, L"—");
        kCol[2] = DK_MUTED;
    }

    env_copy_w(kLab[3], 20, L"达标率");
    if (lim >= 0.0) {
        swprintf(kVal[3], 48, L"%.0f%%", 100.0 * (double)(n - exc) / (double)n);
        kVal[3][47] = 0;
        kCol[3] = exc == 0 ? DK_GREEN : (exc * 5 >= n ? DK_RED : DK_AMBER);
    } else {
        env_copy_w(kVal[3], 48, L"—");
        kCol[3] = DK_MUTED;
    }

    env_copy_w(kLab[4], 20, L"限值");
    if (lim >= 0.0) {
        env_fmt_num(lim, num, 48);
        env_copy_w(kVal[4], 48, num);
        kCol[4] = DK_AMBER;
    } else {
        env_copy_w(kVal[4], 48, L"—");
        kCol[4] = DK_MUTED;
    }

    for (int i = 0; i < 5; i++) {
        RECT cr = { M + i * (cw + gap), ky, M + i * (cw + gap) + cw, ky + kh };
        chart_round_rect(dc, cr, CU(9), DK_CARD, DK_CARD_LINE);
        int dx = cr.left + CU(13), dy = cr.top + CU(15), dr = CU(3);
        HBRUSH db = CreateSolidBrush(kCol[i]);
        HPEN dp = CreatePen(PS_SOLID, 1, kCol[i]);
        HBRUSH odb = (HBRUSH)SelectObject(dc, db);
        HPEN odp = (HPEN)SelectObject(dc, dp);
        Ellipse(dc, dx - dr, dy - dr, dx + dr, dy + dr);
        SelectObject(dc, odb);
        SelectObject(dc, odp);
        DeleteObject(db);
        DeleteObject(dp);
        SelectObject(dc, fCardL);
        SetTextColor(dc, DK_SUB);
        RECT lr = { cr.left + CU(22), cr.top + CU(7), cr.right - CU(6), cr.top + CU(23) };
        DrawTextW(dc, kLab[i], -1, &lr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        SelectObject(dc, fCardV);
        SetTextColor(dc, kCol[i]);
        RECT vr = { cr.left + CU(12), cr.top + CU(26), cr.right - CU(6), cr.bottom - CU(4) };
        DrawTextW(dc, kVal[i], -1, &vr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    }

    /* ---- 绘图面板与坐标区 ---- */
    int y0 = ky + kh + CU(18);
    int y1 = H - CU(50);
    int panelL = M, panelR = W - M, panelT = ky + kh + CU(8), panelB = y1 + CU(24);
    if (panelB > H - CU(20)) panelB = H - CU(20);
    int x0 = M + CU(44), x1 = W - M - CU(10);
    if (x1 - x0 < CU(80) || y1 - y0 < CU(60)) { free(pts); return; }
    RECT panel = { panelL, panelT, panelR, panelB };
    chart_round_rect(dc, panel, CU(10), DK_PANEL, DK_PANEL_LINE);
    int pw = x1 - x0, ph = y1 - y0;

    double top = vmax;
    if (lim > top) top = lim;
    if (!(top > 0.0)) top = 1.0;
    top *= 1.16;
    double step = nice_step(top / 5.0);
    int nt = (int)(top / step);
    if ((double)nt * step < top - 1e-9) nt++;
    if (nt < 1) nt = 1;
    if (nt > 12) nt = 12;
    double ytop = (double)nt * step;
    int yl = -1;
    if (lim >= 0.0 && lim <= ytop) yl = y1 - (int)(lim / ytop * (double)ph);

    /* 数据点坐标：左右各留内边距，首尾点不贴边 */
    int pad = CU(26);
    int pw2 = pw - 2 * pad;
    if (pw2 < CU(20)) { pad = 0; pw2 = pw; }
    POINT *xy = (POINT *)malloc(n * sizeof(POINT));
    if (!xy) { free(pts); return; }
    for (size_t i = 0; i < n; i++) {
        double v = pts[i].r->value;
        xy[i].x = (n == 1) ? x0 + pw / 2 : x0 + pad + (int)((double)i * (double)pw2 / (double)(n - 1));
        xy[i].y = y1 - (int)(v / ytop * (double)ph);
    }
    if (hit) {
        int hn = n < 512 ? (int)n : 512;
        memcpy(hit->xy, xy, (size_t)hn * sizeof(POINT));
        hit->n = hn;
        hit->radius = CU(26);
        if (hit->hover >= hn) hit->hover = -1;
    }
    int hov = (hit && hit->hover >= 0 && hit->hover < hit->n) ? hit->hover : -1;

    /* Y 轴刻度文字：位于绘图区左侧，必须在裁剪区外画，否则会被裁掉 */
    for (int k = 0; k <= nt; k++) {
        double v = step * k;
        int y = y1 - (int)(v / ytop * (double)ph);
        wchar_t lab[32];
        env_fmt_num(v, lab, 32);
        SelectObject(dc, fAxis);
        SetTextColor(dc, DK_MUTED);
        RECT lr = { panelL + CU(8), y - CU(8), x0 - CU(8), y + CU(8) };
        DrawTextW(dc, lab, -1, &lr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    }

    /* 绘图区裁剪：面积、折线、光晕、柱子、悬停参考线都不越出面板 */
    int savedPlot = SaveDC(dc);
    IntersectClipRect(dc, x0 - CU(2), y0 - CU(2), x1 + CU(2), y1 + CU(2));

    /* 折线模式先铺曲线下方的渐变面积，再叠超限区、网格与限值线，层次更通透 */
    POINT *curve = NULL;
    int cm = 0;
    if (g_chartStyle == 0 && n >= 2) {
        curve = chart_smooth(xy, n, y0, y1, &cm);
        if (curve && cm >= 2) chart_area(dc, curve, cm, x0, x1, y0, y1);
    }

    /* 超限区淡红底 */
    if (yl > y0) chart_fill_rect(dc, x0, y0, pw, yl - y0, blend_col(DK_PANEL, DK_RED, 0.07));

    /* 横向网格（在裁剪区内，压在面积上）；Y 轴刻度文字在裁剪区外，单独画 */
    HPEN penGrid = CreatePen(PS_SOLID, 1, DK_GRID);
    HPEN penBase = CreatePen(PS_SOLID, 1, DK_AXIS);
    for (int k = 0; k <= nt; k++) {
        double v = step * k;
        int y = y1 - (int)(v / ytop * (double)ph);
        HPEN op = (HPEN)SelectObject(dc, k == 0 ? penBase : penGrid);
        MoveToEx(dc, x0, y, NULL);
        LineTo(dc, x1, y);
        SelectObject(dc, op);
    }
    DeleteObject(penGrid);
    DeleteObject(penBase);

    if (hov >= 0) {
        HPEN gp = make_dash_pen(RGB(96, 126, 168), CU(1), CU(4), CU(4));
        HPEN og = (HPEN)SelectObject(dc, gp);
        MoveToEx(dc, xy[hov].x, y0, NULL);
        LineTo(dc, xy[hov].x, y1);
        SelectObject(dc, og);
        DeleteObject(gp);
    }

    if (g_chartStyle == 1) {
        chart_bars(dc, xy, pts, n, lim, x0, x1, y0, y1, u, CU(6));
    } else if (curve && cm >= 2) {
        /* 折线：两层较宽的半透明感描边做外发光，再叠主线条 */
        HPEN g1 = make_round_pen(blend_col(DK_PANEL, DK_CYAN, 0.20), CU(10));
        HPEN og = (HPEN)SelectObject(dc, g1);
        Polyline(dc, curve, cm);
        SelectObject(dc, og);
        DeleteObject(g1);
        HPEN g2 = make_round_pen(blend_col(DK_PANEL, DK_CYAN, 0.38), CU(6));
        og = (HPEN)SelectObject(dc, g2);
        Polyline(dc, curve, cm);
        SelectObject(dc, og);
        DeleteObject(g2);
        HPEN ln = make_round_pen(DK_CYAN, CU(3));
        og = (HPEN)SelectObject(dc, ln);
        Polyline(dc, curve, cm);
        SelectObject(dc, og);
        DeleteObject(ln);
    } else if (n == 1) {
        /* 单点：画一条柔和的竖向光柱连到基线 */
        chart_fill_rect(dc, xy[0].x - CU(1), xy[0].y, CU(2), y1 - xy[0].y, blend_col(DK_PANEL, DK_CYAN, 0.45));
    }
    free(curve);

    /* 限值虚线 + 胶囊标签（标签优先放在线下方，避开上方的数据点） */
    if (yl >= y0) {
        HPEN penLim = make_dash_pen(DK_RED, CU(2), CU(9), CU(6));
        HPEN op = (HPEN)SelectObject(dc, penLim);
        MoveToEx(dc, x0, yl, NULL);
        LineTo(dc, x1, yl);
        SelectObject(dc, op);
        DeleteObject(penLim);
        wchar_t ll[64], ls[48];
        env_fmt_num(lim, ls, 48);
        swprintf(ll, 64, L"限值 %ls", ls);
        ll[63] = 0;
        SelectObject(dc, fSub);
        SIZE ts;
        GetTextExtentPoint32W(dc, ll, (int)wcslen(ll), &ts);
        int pillW2 = ts.cx + CU(18), pillH2 = CU(22);
        /* 标签在“左/右 × 线上/线下”四个候选位置里挑与数据点冲突最少的一个 */
        int candX[2] = { x0 + CU(8), x1 - CU(8) - pillW2 };
        int candY[2];
        candY[0] = (yl + CU(8) + pillH2 <= y1) ? (yl + CU(8)) : (yl - CU(8) - pillH2);
        candY[1] = (yl - CU(8) - pillH2 >= y0) ? (yl - CU(8) - pillH2) : (yl + CU(8));
        int pillX = candX[0], pillY = candY[0], bestClash = 1 << 30;
        for (int a = 0; a < 2; a++) {
            for (int b = 0; b < 2; b++) {
                int cl = 0;
                for (size_t i = 0; i < n; i++) {
                    if (xy[i].x >= candX[a] - CU(10) && xy[i].x <= candX[a] + pillW2 + CU(10) &&
                        xy[i].y >= candY[b] - CU(10) && xy[i].y <= candY[b] + pillH2 + CU(10)) cl++;
                }
                if (cl < bestClash) { bestClash = cl; pillX = candX[a]; pillY = candY[b]; }
            }
        }
        RECT plr = { pillX, pillY, pillX + pillW2, pillY + pillH2 };
        chart_round_rect(dc, plr, pillH2, RGB(58, 22, 34), RGB(82, 32, 46));
        SetTextColor(dc, DK_RED_SOFT);
        DrawTextW(dc, ll, -1, &plr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    }

    /* 数据点：光晕 + 圆点；超标点为实心红点带白芯，达标点为青环空心点 */
    int rad = n > 80 ? CU(2.6) : (n > 30 ? CU(3.6) : CU(4.5));
    int glow = n <= 60;
    for (size_t i = 0; i < n; i++) {
        int bad = (lim >= 0.0 && pts[i].r->value > lim);
        COLORREF mc = bad ? DK_RED : DK_CYAN;
        if (glow) {
            for (int k = 0; k < 2; k++) {
                int gr = rad + (k == 0 ? CU(8) : CU(4));
                COLORREF gc = blend_col(DK_PANEL, mc, k == 0 ? 0.14 : 0.28);
                HBRUSH gb = CreateSolidBrush(gc);
                HPEN gp2 = CreatePen(PS_SOLID, 1, gc);
                HBRUSH ogb = (HBRUSH)SelectObject(dc, gb);
                HPEN ogp = (HPEN)SelectObject(dc, gp2);
                Ellipse(dc, xy[i].x - gr, xy[i].y - gr, xy[i].x + gr, xy[i].y + gr);
                SelectObject(dc, ogb);
                SelectObject(dc, ogp);
                DeleteObject(gb);
                DeleteObject(gp2);
            }
        }
        if (bad) {
            HBRUSH fb = CreateSolidBrush(DK_RED);
            HPEN fp = CreatePen(PS_SOLID, 1, RGB(255, 170, 170));
            HBRUSH ofb = (HBRUSH)SelectObject(dc, fb);
            HPEN ofp = (HPEN)SelectObject(dc, fp);
            Ellipse(dc, xy[i].x - rad, xy[i].y - rad, xy[i].x + rad, xy[i].y + rad);
            SelectObject(dc, ofb);
            SelectObject(dc, ofp);
            DeleteObject(fb);
            DeleteObject(fp);
            int cr2 = CU(1.6);
            HBRUSH wb = CreateSolidBrush(RGB(255, 236, 236));
            HPEN wp = CreatePen(PS_SOLID, 1, RGB(255, 236, 236));
            HBRUSH owb = (HBRUSH)SelectObject(dc, wb);
            HPEN owp = (HPEN)SelectObject(dc, wp);
            Ellipse(dc, xy[i].x - cr2, xy[i].y - cr2, xy[i].x + cr2, xy[i].y + cr2);
            SelectObject(dc, owb);
            SelectObject(dc, owp);
            DeleteObject(wb);
            DeleteObject(wp);
        } else {
            HBRUSH fb = CreateSolidBrush(DK_PANEL);
            HPEN fp = CreatePen(PS_SOLID, CU(2), DK_CYAN);
            HBRUSH ofb = (HBRUSH)SelectObject(dc, fb);
            HPEN ofp = (HPEN)SelectObject(dc, fp);
            Ellipse(dc, xy[i].x - rad, xy[i].y - rad, xy[i].x + rad, xy[i].y + rad);
            SelectObject(dc, ofb);
            SelectObject(dc, ofp);
            DeleteObject(fb);
            DeleteObject(fp);
        }
        if ((int)i == hov) {
            int hr = rad + CU(4);
            HPEN hp = CreatePen(PS_SOLID, CU(2), RGB(255, 255, 255));
            HPEN ohp = (HPEN)SelectObject(dc, hp);
            HBRUSH ohb = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, xy[i].x - hr, xy[i].y - hr, xy[i].x + hr, xy[i].y + hr);
            SelectObject(dc, ohb);
            SelectObject(dc, ohp);
            DeleteObject(hp);
        }
        if (g_liveState == 1 && i + 1 == n) {
            /* 最新点：向外扩散的脉冲环，让实时推送在画面上“活”起来 */
            int phase = g_livePulse & 3;
            int pr = rad + CU(5) + phase * CU(4);
            COLORREF pc = blend_col(DK_PANEL, mc, 0.72 - 0.16 * phase);
            HPEN pp = CreatePen(PS_SOLID, CU(2), pc);
            HPEN opp = (HPEN)SelectObject(dc, pp);
            HBRUSH opb = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
            Ellipse(dc, xy[i].x - pr, xy[i].y - pr, xy[i].x + pr, xy[i].y + pr);
            SelectObject(dc, opb);
            SelectObject(dc, opp);
            DeleteObject(pp);
        }
    }

    /* 数值标签：点少时全部标出；点多时只标峰值和最小值，其余靠悬停查看，避免满屏数字 */
    size_t iMax = 0, iMin = 0;
    for (size_t i = 1; i < n; i++) {
        if (pts[i].r->value > pts[iMax].r->value) iMax = i;
        if (pts[i].r->value < pts[iMin].r->value) iMin = i;
    }
    SelectObject(dc, fLab);
    for (size_t i = 0; i < n; i++) {
        if (n > 8 && i != iMax && i != iMin) continue;
        wchar_t vb[32];
        env_fmt_num(pts[i].r->value, vb, 32);
        int bad = (lim >= 0.0 && pts[i].r->value > lim);
        SetTextColor(dc, bad ? DK_RED_SOFT : RGB(190, 210, 238));
        /* 达标点若紧贴限值线，标签改放点下方，避免和红色虚线叠在一起 */
        int below = (yl >= y0 && pts[i].r->value <= lim && (yl - xy[i].y) < CU(30) && (xy[i].y - yl) < CU(30));
        RECT vr = below ? (RECT){ xy[i].x - CU(40), xy[i].y + CU(9), xy[i].x + CU(40), xy[i].y + CU(27) }
                        : (RECT){ xy[i].x - CU(40), xy[i].y - CU(27), xy[i].x + CU(40), xy[i].y - CU(9) };
        DrawTextW(dc, vb, -1, &vr, DT_CENTER | (below ? DT_TOP : DT_BOTTOM) | DT_SINGLELINE | DT_NOPREFIX);
    }

    RestoreDC(dc, savedPlot);

    /* 横轴时间标签：自动抽稀 */
    SelectObject(dc, fAxis);
    int maxLab = pw / CU(88);
    if (maxLab < 1) maxLab = 1;
    size_t stepK = (n + (size_t)maxLab - 1) / (size_t)maxLab;
    if (stepK < 1) stepK = 1;
    int sameDay = (n > 1 && wcslen(pts[0].key) >= 19 && wcslen(pts[n - 1].key) >= 19 &&
                   wcsncmp(pts[0].key, pts[n - 1].key, 10) == 0);
    for (size_t i = 0; i < n; i += stepK) {
        const wchar_t *k = pts[i].key;
        size_t kl = wcslen(k);
        wchar_t lab[48];
        int iso = (kl >= 10 && k[4] == L'-' && k[7] == L'-');
        if (iso && kl >= 19 && sameDay) env_copy_w(lab, 48, k + 11);   /* 同一天：2026-03-22 13:00:03 → 13:00:03 */
        else if (iso && kl >= 16) env_copy_w(lab, 48, k + 5);        /* 2026-03-21 08:00 → 03-21 08:00 */
        else if (iso && kl == 10) env_copy_w(lab, 48, k + 5);   /* 2026-03-21 → 03-21 */
        else env_copy_w(lab, 48, k);
        RECT lr = { xy[i].x - CU(46), y1 + CU(5), xy[i].x + CU(46), y1 + CU(21) };
        SetTextColor(dc, DK_MUTED);
        DrawTextW(dc, lab, -1, &lr, DT_CENTER | DT_TOP | DT_SINGLELINE | DT_NOPREFIX);
    }

    /* 悬停提示卡 */
    if (hov >= 0) {
        const EnvRecord *r = pts[hov].r;
        int bad = (lim >= 0.0 && r->value > lim);
        wchar_t vbuf[48], line1[96], line2[96], line3[96], lstr[48];
        env_fmt_num(r->value, vbuf, 48);
        env_copy_w(line1, 96, pts[hov].key);
        swprintf(line2, 96, L"数值 %ls", vbuf);
        line2[95] = 0;
        if (lim >= 0.0) {
            env_fmt_num(lim, lstr, 48);
            swprintf(line3, 96, L"限值 %ls · %ls", lstr, bad ? L"超标" : L"达标");
        } else {
            env_copy_w(line3, 96, L"该因子无标准限值");
        }
        line3[95] = 0;

        int tw = CU(176), th = CU(76);
        int tx = xy[hov].x + CU(16), ty = xy[hov].y - th - CU(14);
        if (tx + tw > W - M) tx = xy[hov].x - tw - CU(16);
        if (tx < M) tx = M;
        if (ty < y0) ty = xy[hov].y + CU(16);
        if (ty + th > H - CU(10)) ty = H - CU(10) - th;
        RECT sh = { tx + CU(3), ty + CU(3), tx + tw + CU(3), ty + th + CU(3) };
        chart_round_rect(dc, sh, CU(9), RGB(5, 9, 18), RGB(5, 9, 18));
        RECT trc = { tx, ty, tx + tw, ty + th };
        chart_round_rect(dc, trc, CU(9), RGB(16, 27, 48), RGB(78, 118, 170));
        SelectObject(dc, fTipT);
        SetTextColor(dc, DK_SUB);
        RECT r1 = { tx + CU(12), ty + CU(7), tx + tw - CU(8), ty + CU(23) };
        DrawTextW(dc, line1, -1, &r1, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
        SelectObject(dc, fTipV);
        SetTextColor(dc, bad ? DK_RED_SOFT : DK_CYAN_SOFT);
        RECT r2 = { tx + CU(12), ty + CU(24), tx + tw - CU(8), ty + CU(47) };
        DrawTextW(dc, line2, -1, &r2, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        SelectObject(dc, fSub);
        SetTextColor(dc, lim < 0.0 ? DK_MUTED : (bad ? DK_RED_SOFT : DK_GREEN));
        RECT r3 = { tx + CU(12), ty + CU(50), tx + tw - CU(8), ty + CU(68) };
        DrawTextW(dc, line3, -1, &r3, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    }

    /* ---- 底部图例 + 操作提示 ---- */
    int ly = H - CU(20);
    int lx = M;
    SelectObject(dc, fSub);
    if (g_chartStyle == 1) {
        chart_fill_rect(dc, lx + CU(3), ly + CU(4), CU(10), CU(10), DK_CYAN);
    } else {
        HPEN lp = make_round_pen(DK_CYAN, CU(2));
        HPEN olp = (HPEN)SelectObject(dc, lp);
        MoveToEx(dc, lx, ly + CU(9), NULL);
        LineTo(dc, lx + CU(18), ly + CU(9));
        SelectObject(dc, olp);
        DeleteObject(lp);
        HBRUSH b = CreateSolidBrush(DK_CYAN);
        HPEN p = CreatePen(PS_SOLID, 1, DK_CYAN);
        HBRUSH ob = (HBRUSH)SelectObject(dc, b);
        HPEN op = (HPEN)SelectObject(dc, p);
        Ellipse(dc, lx + CU(6), ly + CU(6), lx + CU(12), ly + CU(12));
        SelectObject(dc, ob);
        SelectObject(dc, op);
        DeleteObject(b);
        DeleteObject(p);
    }
    SetTextColor(dc, DK_SUB);
    RECT lr = { lx + CU(24), ly, lx + CU(86), ly + CU(18) };
    DrawTextW(dc, L"监测值", -1, &lr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    lx += CU(88);
    if (lim >= 0.0) {
        HPEN lp = make_dash_pen(DK_RED, CU(2), CU(6), CU(4));
        HPEN olp = (HPEN)SelectObject(dc, lp);
        MoveToEx(dc, lx, ly + CU(9), NULL);
        LineTo(dc, lx + CU(20), ly + CU(9));
        SelectObject(dc, olp);
        DeleteObject(lp);
        RECT r = { lx + CU(26), ly, lx + CU(70), ly + CU(18) };
        DrawTextW(dc, L"限值", -1, &r, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        lx += CU(72);
        HBRUSH b = CreateSolidBrush(DK_RED);
        HPEN p = CreatePen(PS_SOLID, 1, DK_RED);
        HBRUSH ob = (HBRUSH)SelectObject(dc, b);
        HPEN op = (HPEN)SelectObject(dc, p);
        Ellipse(dc, lx + CU(3), ly + CU(5), lx + CU(11), ly + CU(13));
        SelectObject(dc, ob);
        SelectObject(dc, op);
        DeleteObject(b);
        DeleteObject(p);
        RECT r2 = { lx + CU(17), ly, lx + CU(74), ly + CU(18) };
        DrawTextW(dc, L"超标点", -1, &r2, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        lx += CU(76);
        HBRUSH b2 = CreateSolidBrush(DK_PANEL);
        HPEN p2 = CreatePen(PS_SOLID, CU(2), DK_CYAN);
        HBRUSH ob2 = (HBRUSH)SelectObject(dc, b2);
        HPEN op2 = (HPEN)SelectObject(dc, p2);
        Ellipse(dc, lx + CU(3), ly + CU(5), lx + CU(11), ly + CU(13));
        SelectObject(dc, ob2);
        SelectObject(dc, op2);
        DeleteObject(b2);
        DeleteObject(p2);
        RECT r3 = { lx + CU(17), ly, lx + CU(74), ly + CU(18) };
        DrawTextW(dc, L"达标点", -1, &r3, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    }
    const wchar_t *hint = fullscreen ? L"按 Esc 或双击退出全屏 ｜ 筛选栏切换站点与因子"
                                     : L"双击图表进入全屏展示 ｜ 筛选栏切换站点与因子";
    SetTextColor(dc, DK_MUTED);
    RECT hr = { W / 2, H - CU(28), W - M, H - CU(8) };
    DrawTextW(dc, hint, -1, &hr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    free(xy);
    free(pts);
}

#undef CU

static void set_chart_style(int s)
{
    if (g_chartStyle == s) return;
    g_chartStyle = s;
    g_hitMain.hover = -1;
    g_hitBig.hover = -1;
    if (g_chart) InvalidateRect(g_chart, NULL, FALSE);
    if (g_bigWnd) InvalidateRect(g_bigWnd, NULL, FALSE);
    log_printf(L"【趋势图】切换为%ls。\r\n", s ? L"柱状图" : L"折线图");
}

/* 打开全屏大屏展示窗口（独立置顶窗口，覆盖整个屏幕） */
static void open_big_chart(void)
{
    if (g_bigWnd) {
        SetForegroundWindow(g_bigWnd);
        return;
    }
    int sw = GetSystemMetrics(SM_CXSCREEN), sh = GetSystemMetrics(SM_CYSCREEN);
    g_hitBig.n = 0;
    g_hitBig.hover = -1;
    g_hitBig.hasToggle = 0;
    g_bigWnd = CreateWindowExW(WS_EX_TOPMOST, L"EnvBigWnd", L"趋势图 - 全屏展示",
                               WS_POPUP | WS_VISIBLE, 0, 0, sw, sh,
                               g_hwnd, NULL, g_inst, NULL);
    if (!g_bigWnd) return;
    ShowWindow(g_bigWnd, SW_SHOW);
    SetForegroundWindow(g_bigWnd);
    SetFocus(g_bigWnd);
    log_printf(L"【全屏展示】已进入全屏趋势看板：按 Esc 或双击退出。\r\n");
}

static LRESULT CALLBACK chart_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        int W = rc.right, H = rc.bottom;
        if (W > 0 && H > 0) {
            HDC mem = CreateCompatibleDC(dc);
            HBITMAP bmp = CreateCompatibleBitmap(dc, W, H);
            HBITMAP ob = (HBITMAP)SelectObject(mem, bmp);
            chart_draw(mem, W, H, &g_hitMain, 0);
            BitBlt(dc, 0, 0, W, H, mem, 0, 0, SRCCOPY);
            SelectObject(mem, ob);
            DeleteObject(bmp);
            DeleteDC(mem);
        }
        EndPaint(h, &ps);
        return 0;
    }
    case WM_ERASEBKGND:
        return 1;
    case WM_SIZE:
        g_hitMain.n = 0;
        g_hitMain.hover = -1;
        InvalidateRect(h, NULL, FALSE);
        return 0;
    case WM_MOUSEMOVE: {
        int idx = chart_nearest(&g_hitMain, (short)LOWORD(lp), (short)HIWORD(lp));
        if (idx != g_hitMain.hover) {
            g_hitMain.hover = idx;
            InvalidateRect(h, NULL, FALSE);
        }
        TRACKMOUSEEVENT tme;
        tme.cbSize = sizeof(tme);
        tme.dwFlags = TME_LEAVE;
        tme.hwndTrack = h;
        tme.dwHoverTime = 0;
        TrackMouseEvent(&tme);
        return 0;
    }
    case WM_MOUSELEAVE:
        if (g_hitMain.hover != -1) {
            g_hitMain.hover = -1;
            InvalidateRect(h, NULL, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        if (g_hitMain.hasToggle) {
            if (PtInRect(&g_hitMain.rLine, pt)) { set_chart_style(0); return 0; }
            if (PtInRect(&g_hitMain.rBar, pt)) { set_chart_style(1); return 0; }
        }
        SetFocus(g_hwnd);
        return 0;
    }
    case WM_LBUTTONDBLCLK: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        if (g_hitMain.hasToggle && (PtInRect(&g_hitMain.rLine, pt) || PtInRect(&g_hitMain.rBar, pt)))
            return 0;
        open_big_chart();
        return 0;
    }
    case WM_DROPFILES:
        SendMessageW(GetParent(h), WM_DROPFILES, wp, lp);
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

static LRESULT CALLBACK big_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        int W = rc.right, H = rc.bottom;
        if (W > 0 && H > 0) {
            HDC mem = CreateCompatibleDC(dc);
            HBITMAP bmp = CreateCompatibleBitmap(dc, W, H);
            HBITMAP ob = (HBITMAP)SelectObject(mem, bmp);
            chart_draw(mem, W, H, &g_hitBig, 1);
            BitBlt(dc, 0, 0, W, H, mem, 0, 0, SRCCOPY);
            SelectObject(mem, ob);
            DeleteObject(bmp);
            DeleteDC(mem);
        }
        EndPaint(h, &ps);
        return 0;
    }
    case WM_ERASEBKGND:
        return 1;
    case WM_KEYDOWN:
        if (wp == VK_ESCAPE) { DestroyWindow(h); return 0; }
        return 0;
    case WM_LBUTTONDOWN: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        if (g_hitBig.hasToggle) {
            if (PtInRect(&g_hitBig.rLine, pt)) { set_chart_style(0); return 0; }
            if (PtInRect(&g_hitBig.rBar, pt)) { set_chart_style(1); return 0; }
            if (PtInRect(&g_hitBig.rExit, pt)) { DestroyWindow(h); return 0; }
        }
        SetFocus(h);
        return 0;
    }
    case WM_LBUTTONDBLCLK: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        if (g_hitBig.hasToggle && (PtInRect(&g_hitBig.rLine, pt) || PtInRect(&g_hitBig.rBar, pt)))
            return 0;
        DestroyWindow(h);
        return 0;
    }
    case WM_MOUSEMOVE: {
        int idx = chart_nearest(&g_hitBig, (short)LOWORD(lp), (short)HIWORD(lp));
        if (idx != g_hitBig.hover) {
            g_hitBig.hover = idx;
            InvalidateRect(h, NULL, FALSE);
        }
        TRACKMOUSEEVENT tme;
        tme.cbSize = sizeof(tme);
        tme.dwFlags = TME_LEAVE;
        tme.hwndTrack = h;
        tme.dwHoverTime = 0;
        TrackMouseEvent(&tme);
        return 0;
    }
    case WM_MOUSELEAVE:
        if (g_hitBig.hover != -1) {
            g_hitBig.hover = -1;
            InvalidateRect(h, NULL, FALSE);
        }
        return 0;
    case WM_DESTROY:
        g_bigWnd = NULL;
        if (g_chart) InvalidateRect(g_chart, NULL, FALSE);
        if (g_hwnd) SetForegroundWindow(g_hwnd);
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

/* ---------------- 自绘：左侧导航项、扁平按钮、窗口底色 ---------------- */

#define SIDEBAR_W 240
#define NAV_ITEM_H 44

static void fill_rect_color(HDC dc, int x, int y, int w, int h, COLORREF col)
{
    RECT r = { x, y, x + w, y + h };
    HBRUSH b = CreateSolidBrush(col);
    FillRect(dc, &r, b);
    DeleteObject(b);
}

static void round_rect_color(HDC dc, RECT r, int radius, COLORREF fill, COLORREF border)
{
    HBRUSH b = CreateSolidBrush(fill);
    HPEN p = CreatePen(PS_SOLID, 1, border);
    HBRUSH ob = (HBRUSH)SelectObject(dc, b);
    HPEN op = (HPEN)SelectObject(dc, p);
    RoundRect(dc, r.left, r.top, r.right, r.bottom, radius, radius);
    SelectObject(dc, ob);
    SelectObject(dc, op);
    DeleteObject(b);
    DeleteObject(p);
}

/* 导航项左侧的 16x16 小图标：柱状图 / 列表 / 折线（全部用 GDI 基本图元画） */
static void nav_icon(HDC dc, int idx, int x, int y, COLORREF col)
{
    if (idx == 0) {
        static const int hs[3] = { 7, 11, 15 };
        int bw = SC(3), gap = SC(2), base = y + SC(15);
        for (int i = 0; i < 3; i++)
            fill_rect_color(dc, x + i * (bw + gap), base - SC(hs[i]), bw, SC(hs[i]), col);
    } else if (idx == 1) {
        int dot = SC(3), lh = SC(2), lw = SC(11);
        for (int i = 0; i < 3; i++) {
            int yy = y + SC(2) + i * SC(5);
            fill_rect_color(dc, x, yy, dot, dot, col);
            fill_rect_color(dc, x + SC(5), yy + (dot - lh) / 2, lw, lh, col);
        }
    } else if (idx == 3) {
        static const int ws[3] = { 15, 11, 7 };      /* 三条长短不一的横条：排名 */
        for (int i = 0; i < 3; i++)
            fill_rect_color(dc, x, y + SC(2) + i * SC(5), SC(ws[i]), SC(3), col);
    } else {
        HPEN p = CreatePen(PS_SOLID, SC(2), col);
        HPEN op = (HPEN)SelectObject(dc, p);
        POINT pts[4] = {
            { x, y + SC(12) }, { x + SC(5), y + SC(7) },
            { x + SC(9), y + SC(10) }, { x + SC(15), y + SC(2) }
        };
        Polyline(dc, pts, 4);
        SelectObject(dc, op);
        DeleteObject(p);
        int d = SC(3);
        fill_rect_color(dc, x + SC(14) - d / 2, y + SC(2) - d / 2, d, d, col);
    }
}

/* 左侧“功能”列表的一项：选中时蓝底白字圆角条，悬停浅蓝，右侧显示当前数量 */
static void draw_nav_item(const DRAWITEMSTRUCT *dis)
{
    int idx = (int)dis->itemID;
    if (idx < 0 || idx >= 4) return;
    HDC dc = dis->hDC;
    RECT rc = dis->rcItem;
    int sel = ((int)SendMessageW(g_nav, LB_GETCURSEL, 0, 0) == idx);
    int hot = (!sel && g_navHot == idx);

    FillRect(dc, &rc, g_brSidebar);
    RECT pill = { rc.left + SC(1), rc.top + SC(2), rc.right - SC(1), rc.bottom - SC(2) };
    if (sel) round_rect_color(dc, pill, SC(12), COL_NAV_SEL, COL_NAV_SEL);
    else if (hot) round_rect_color(dc, pill, SC(12), COL_NAV_HOT, COL_NAV_HOT);

    int iconX = pill.left + SC(12);
    int iconY = rc.top + (rc.bottom - rc.top - SC(16)) / 2;
    nav_icon(dc, idx, iconX, iconY, sel ? RGB(255, 255, 255) : COL_ACCENT);

    wchar_t count[32];
    count[0] = 0;
    if (idx == 0) swprintf(count, 32, L"%u 组", (unsigned)g_nstats);
    else if (idx == 1) swprintf(count, 32, L"%u 条", (unsigned)g_ds.count);
    else if (idx == 3) swprintf(count, 32, L"%u 站", (unsigned)g_nstations);
    count[31] = 0;

    SetBkMode(dc, TRANSPARENT);
    HFONT old = (HFONT)SelectObject(dc, g_font);
    int cw = count[0] ? SC(64) : 0;
    RECT tr = { iconX + SC(26), rc.top, rc.right - SC(12) - cw, rc.bottom };
    SetTextColor(dc, sel ? RGB(255, 255, 255) : COL_NAV_TEXT);
    static const wchar_t *titles[4] = { L"统计报表", L"记录明细", L"趋势图", L"站点排名" };
    DrawTextW(dc, titles[idx], -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);

    if (count[0]) {
        SelectObject(dc, g_fSmall ? g_fSmall : g_font);
        SetTextColor(dc, sel ? RGB(208, 228, 248) : COL_NAV_SUB);
        RECT cr = { rc.right - SC(12) - cw, rc.top, rc.right - SC(12), rc.bottom };
        DrawTextW(dc, count, -1, &cr, DT_RIGHT | DT_VCENTER | DT_SINGLELINE);
    }
    SelectObject(dc, old);
}

/* 按钮自绘：深色主题。导入为主按钮（蓝底），清空为红字，其余深色描边；下拉框走专门分支 */
static void draw_button(const DRAWITEMSTRUCT *dis)
{
    int id = (int)dis->CtlID;
    int primary = (id == IDC_BTN_IMPORT || id == IDC_BTN_LIVE);
    int danger = (id == IDC_BTN_CLEAR || id == IDC_BTN_LIVESTOP);
    int disabled = (dis->itemState & ODS_DISABLED) != 0;
    int down = (dis->itemState & ODS_SELECTED) != 0;
    int hot = (!disabled && g_hotBtn == dis->hwndItem);
    int inSidebar = (id == IDC_BTN_IMPORT || id == IDC_BTN_EXPORT || id == IDC_BTN_EXCEED ||
                     id == IDC_BTN_CLEAR || id == IDC_BTN_LIVE || id == IDC_BTN_LIVESTOP ||
                     id == IDC_BTN_ADD || id == IDC_BTN_SAVE || id == IDC_BTN_DEL);

    HDC dc = dis->hDC;
    RECT rc = dis->rcItem;
    FillRect(dc, &rc, inSidebar ? g_brSidebar : g_brContent);

    if (id == IDC_SEL_STATION || id == IDC_SEL_FACTOR) {
        /* 现代下拉框：深色输入底 + 右侧小箭头 */
        COLORREF bg = down ? COL_BTN_DOWN : (hot ? COL_BTN_HOT : COL_FIELD);
        COLORREF border = hot ? COL_ACCENT : COL_BTN_BORDER;
        RECT r = { rc.left, rc.top, rc.right, rc.bottom - 1 };
        round_rect_color(dc, r, SC(7), bg, border);
        wchar_t text[128];
        GetWindowTextW(dis->hwndItem, text, 128);
        text[127] = 0;
        SetBkMode(dc, TRANSPARENT);
        HFONT old = (HFONT)SelectObject(dc, g_font);
        SetTextColor(dc, COL_TEXT_DARK);
        RECT tr = r;
        tr.left += SC(10);
        tr.right -= SC(26);
        DrawTextW(dc, text, -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
        int ax = r.right - SC(15), ay = (r.top + r.bottom) / 2 - SC(1);
        HPEN pen = CreatePen(PS_SOLID, SC(2), COL_TEXT_GRAY);
        HPEN open = (HPEN)SelectObject(dc, pen);
        MoveToEx(dc, ax - SC(4), ay - SC(2), NULL);
        LineTo(dc, ax, ay + SC(2));
        LineTo(dc, ax + SC(4), ay - SC(2));
        SelectObject(dc, open);
        DeleteObject(pen);
        SelectObject(dc, old);
        return;
    }

    COLORREF bg, border, fg;
    if (primary) {
        COLORREF cbase = COL_PRIMARY, chot = COL_PRIMARY_HOT, cdown = COL_PRIMARY_DOWN;
        if (id == IDC_BTN_LIVE && g_liveState == 1) {   /* 推送中：琥珀色，和普通蓝色主按钮区分 */
            cbase = RGB(217, 119, 6);
            chot = RGB(234, 138, 20);
            cdown = RGB(180, 96, 5);
        }
        bg = disabled ? RGB(34, 46, 68) : (down ? cdown : (hot ? chot : cbase));
        border = bg;
        fg = disabled ? RGB(110, 122, 142) : RGB(255, 255, 255);
    } else {
        bg = disabled ? RGB(14, 22, 38) : (down ? COL_BTN_DOWN : (hot ? COL_BTN_HOT : COL_BTN_BG));
        border = disabled ? RGB(28, 40, 62) : COL_BTN_BORDER;
        if (disabled) fg = RGB(86, 98, 118);
        else if (danger) fg = COL_DANGER;
        else fg = RGB(214, 224, 240);
    }
    RECT r = { rc.left, rc.top, rc.right, rc.bottom - 1 };
    round_rect_color(dc, r, SC(7), bg, border);

    wchar_t text[64];
    GetWindowTextW(dis->hwndItem, text, 64);
    text[63] = 0;
    SetBkMode(dc, TRANSPARENT);
    HFONT old = (HFONT)SelectObject(dc, primary && g_fBold ? g_fBold : g_font);
    RECT tr = r;
    if (down && !disabled) OffsetRect(&tr, 0, SC(1));
    SetTextColor(dc, fg);
    DrawTextW(dc, text, -1, &tr, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    if ((dis->itemState & ODS_FOCUS) && !disabled) {
        RECT fr = r;
        InflateRect(&fr, -SC(3), -SC(3));
        DrawFocusRect(dc, &fr);
    }
    SelectObject(dc, old);
}

/* 按钮悬停：鼠标进入/离开时重绘，WM_DRAWITEM 里据此选高亮底色 */
static LRESULT CALLBACK btn_hover_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref)
{
    (void)wp; (void)id; (void)ref;
    if (msg == WM_MOUSEMOVE) {
        if (g_hotBtn != h) {
            HWND old = g_hotBtn;
            g_hotBtn = h;
            if (old) InvalidateRect(old, NULL, FALSE);
            InvalidateRect(h, NULL, FALSE);
        }
        TRACKMOUSEEVENT tme;
        tme.cbSize = sizeof(tme);
        tme.dwFlags = TME_LEAVE;
        tme.hwndTrack = h;
        tme.dwHoverTime = 0;
        TrackMouseEvent(&tme);
    } else if (msg == WM_MOUSELEAVE) {
        if (g_hotBtn == h) {
            g_hotBtn = NULL;
            InvalidateRect(h, NULL, FALSE);
        }
    }
    return DefSubclassProc(h, msg, wp, lp);
}

/* 导航列表悬停：记录鼠标下的项，重绘出浅蓝底 */
static LRESULT CALLBACK nav_hover_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref)
{
    (void)wp; (void)id; (void)ref;
    if (msg == WM_MOUSEMOVE) {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        LRESULT r = SendMessageW(h, LB_ITEMFROMPOINT, 0, MAKELPARAM(pt.x, pt.y));
        int idx = (int)(r & 0xFFFF);
        if (HIWORD(r)) idx = -1;      /* 不在任何一项上 */
        if (idx != g_navHot) {
            g_navHot = idx;
            InvalidateRect(h, NULL, FALSE);
        }
        TRACKMOUSEEVENT tme;
        tme.cbSize = sizeof(tme);
        tme.dwFlags = TME_LEAVE;
        tme.hwndTrack = h;
        tme.dwHoverTime = 0;
        TrackMouseEvent(&tme);
    } else if (msg == WM_MOUSELEAVE) {
        if (g_navHot != -1) {
            g_navHot = -1;
            InvalidateRect(h, NULL, FALSE);
        }
    }
    return DefSubclassProc(h, msg, wp, lp);
}

/* 自绘深色标题栏：品牌名 + 最小化/最大化/关闭按钮 */
static void draw_title_bar(HDC dc, int W)
{
    int th = SC(TITLE_H);
    fill_rect_color(dc, 0, 0, W, th, RGB(10, 17, 30));
    fill_rect_color(dc, 0, th - 1, W, 1, COL_LINE);
    SetBkMode(dc, TRANSPARENT);

    RECT ab = { SC(16), SC(12), SC(20), SC(28) };
    round_rect_color(dc, ab, SC(2), COL_ACCENT, COL_ACCENT);
    HFONT old = (HFONT)SelectObject(dc, g_fBrand ? g_fBrand : g_font);
    SetTextColor(dc, COL_TEXT_DARK);
    RECT br = { SC(30), 0, SC(164), th };
    DrawTextW(dc, L"环境监测系统", -1, &br, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, g_fSmall ? g_fSmall : g_font);
    SetTextColor(dc, COL_NAV_SUB);
    RECT sr = { SC(164), 0, SC(480), th };
    DrawTextW(dc, L"数据记录与统计分析", -1, &sr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
    SelectObject(dc, old);

    RECT btns[3] = { g_rMinP, g_rMaxP, g_rCloseP };
    for (int i = 0; i < 3; i++) {
        int hot = (g_titleHot == i + 1);
        COLORREF bg = hot ? (i == 2 ? RGB(232, 17, 35) : RGB(26, 40, 66)) : RGB(10, 17, 30);
        fill_rect_color(dc, btns[i].left, btns[i].top, btns[i].right - btns[i].left, btns[i].bottom - btns[i].top, bg);
        COLORREF fg = (hot && i == 2) ? RGB(255, 255, 255) : RGB(200, 210, 226);
        int cx = (btns[i].left + btns[i].right) / 2, cy = (btns[i].top + btns[i].bottom) / 2;
        int lw = SC(1);
        if (lw < 1) lw = 1;
        HPEN pen = CreatePen(PS_SOLID, lw, fg);
        HPEN op = (HPEN)SelectObject(dc, pen);
        if (i == 0) {
            MoveToEx(dc, cx - SC(5), cy, NULL);
            LineTo(dc, cx + SC(5), cy);
        } else if (i == 1) {
            HBRUSH ob = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
            if (IsZoomed(g_hwnd)) {
                Rectangle(dc, cx - SC(5), cy - SC(3), cx + SC(3), cy + SC(5));
                MoveToEx(dc, cx - SC(3), cy - SC(5), NULL);
                LineTo(dc, cx + SC(5), cy - SC(5));
                LineTo(dc, cx + SC(5), cy + SC(3));
            } else {
                Rectangle(dc, cx - SC(5), cy - SC(5), cx + SC(5), cy + SC(5));
            }
            SelectObject(dc, ob);
        } else {
            MoveToEx(dc, cx - SC(5), cy - SC(5), NULL);
            LineTo(dc, cx + SC(5), cy + SC(5));
            MoveToEx(dc, cx + SC(5), cy - SC(5), NULL);
            LineTo(dc, cx - SC(5), cy + SC(5));
        }
        SelectObject(dc, op);
        DeleteObject(pen);
    }
}

/* 主窗口底色：深色侧栏 + 深色内容区 + 标题栏 + 列表/日志卡片底 + 分隔线，WM_PAINT 一次画完 */
static void paint_main(HWND hwnd)
{
    PAINTSTRUCT ps;
    HDC dc = BeginPaint(hwnd, &ps);
    RECT rc;
    GetClientRect(hwnd, &rc);
    int sw = SC(SIDEBAR_W);
    RECT sr = { 0, 0, sw, rc.bottom };
    RECT cr = { sw, 0, rc.right, rc.bottom };
    FillRect(dc, &sr, g_brSidebar);
    FillRect(dc, &cr, g_brContent);
    fill_rect_color(dc, sw, 0, SC(1), rc.bottom, COL_LINE);
    if (g_hasCards) {
        RECT cl = { SC(g_cardList.left), SC(g_cardList.top), SC(g_cardList.right), SC(g_cardList.bottom) };
        round_rect_color(dc, cl, SC(10), COL_CARD, COL_CARD_LINE);
        RECT lg = { SC(g_cardLog.left), SC(g_cardLog.top), SC(g_cardLog.right), SC(g_cardLog.bottom) };
        round_rect_color(dc, lg, SC(10), COL_CARD, COL_CARD_LINE);
    }
    draw_title_bar(dc, rc.right);
    int sy = rc.bottom - SC(30);
    if (sy > 0) fill_rect_color(dc, sw + SC(1), sy, rc.right - sw, SC(1), COL_LINE);
    EndPaint(hwnd, &ps);
}

/* 判断某个静态控件是否位于左侧白底导航栏（用于 WM_CTLCOLORSTATIC 选底色） */
static int is_sidebar_id(int id)
{
    switch (id) {
    case IDC_LBL_BRAND: case IDC_LBL_BRANDSUB: case IDC_LBL_SEC_VIEW:
    case IDC_LBL_SEC_DATA: case IDC_LBL_SEC_LIVE: case IDC_LBL_SEC_EDIT: case IDC_LBL_HINT:
    case IDC_LBL_STATION: case IDC_LBL_TIME: case IDC_LBL_FACTOR: case IDC_LBL_VALUE:
        return 1;
    }
    return 0;
}

/* ---------------- 布局 ---------------- */

/* 给子控件套一个圆角窗口区域（列表 / 日志 / 输入框），配合深色卡片显得更现代 */
static void round_child(HWND h, int radius)
{
    if (!h) return;
    RECT rc;
    GetClientRect(h, &rc);
    int w = rc.right - rc.left, ht = rc.bottom - rc.top;
    if (w <= 0 || ht <= 0) return;
    int r = SC(radius);
    HRGN rg = CreateRoundRectRgn(0, 0, w + 1, ht + 1, r * 2, r * 2);
    if (rg) SetWindowRgn(h, rg, TRUE);   /* 设置成功后区域归系统所有，不再 DeleteObject */
}

static void layout(HWND hwnd)
{
    RECT rc;
    GetClientRect(hwnd, &rc);
    /* 先换算成 96dpi 逻辑尺寸做布局计算，MoveWindow 时再乘回 DPI 比例 */
    int W = MulDiv(rc.right - rc.left, 96, g_dpi);
    int H = MulDiv(rc.bottom - rc.top, 96, g_dpi);

    /* ---- 左侧导航栏：品牌 / 功能列表 / 数据操作 / 手动录入表单 ---- */
    const int PAD = 14;
    int sx = PAD, sw = SIDEBAR_W - 2 * PAD;
    int y = TITLE_H + 16;
    ShowWindow(g_lblBrand, SW_HIDE);        /* 品牌名已移到顶部自绘标题栏 */
    ShowWindow(g_lblBrandSub, SW_HIDE);
    MoveWindow(g_lblSecView, SC(sx), SC(y), SC(sw), SC(18), TRUE); y += 18 + 2;
    MoveWindow(g_nav, SC(sx), SC(y), SC(sw), SC(NAV_ITEM_H * 4), TRUE); y += NAV_ITEM_H * 4 + 10;

    MoveWindow(g_lblSecData, SC(sx), SC(y), SC(sw), SC(18), TRUE); y += 18 + 4;
    MoveWindow(g_btnImport, SC(sx), SC(y), SC(sw), SC(34), TRUE); y += 34 + 8;
    MoveWindow(g_btnExport, SC(sx), SC(y), SC(sw), SC(30), TRUE); y += 30 + 6;
    MoveWindow(g_btnExceed, SC(sx), SC(y), SC(sw), SC(30), TRUE); y += 30 + 6;
    MoveWindow(g_btnClear, SC(sx), SC(y), SC(sw), SC(30), TRUE); y += 30 + 8;

    MoveWindow(g_lblSecLive, SC(sx), SC(y), SC(sw), SC(18), TRUE); y += 18 + 4;
    const int stopW = 60;
    MoveWindow(g_btnLive, SC(sx), SC(y), SC(sw - stopW - 6), SC(30), TRUE);
    MoveWindow(g_btnLiveStop, SC(sx + sw - stopW), SC(y), SC(stopW), SC(30), TRUE);
    y += 30 + 8;

    MoveWindow(g_lblSecEdit, SC(sx), SC(y), SC(sw), SC(18), TRUE); y += 18 + 4;
    const int LW = 34, EH = 28, RH = 30;
    MoveWindow(g_lblStation, SC(sx), SC(y), SC(LW), SC(EH + 2), TRUE);
    MoveWindow(g_edStation, SC(sx + LW), SC(y + 1), SC(sw - LW), SC(EH), TRUE); round_child(g_edStation, 6); y += RH;
    MoveWindow(g_lblTime, SC(sx), SC(y), SC(LW), SC(EH + 2), TRUE);
    MoveWindow(g_edTime, SC(sx + LW), SC(y + 1), SC(sw - LW), SC(EH), TRUE); round_child(g_edTime, 6); y += RH;
    MoveWindow(g_lblFactor, SC(sx), SC(y), SC(LW), SC(EH + 2), TRUE);
    MoveWindow(g_edFactor, SC(sx + LW), SC(y + 1), SC(sw - LW), SC(EH), TRUE); round_child(g_edFactor, 6); y += RH;
    MoveWindow(g_lblValue, SC(sx), SC(y), SC(LW), SC(EH + 2), TRUE);
    MoveWindow(g_edValue, SC(sx + LW), SC(y + 1), SC(sw - LW), SC(EH), TRUE); round_child(g_edValue, 6); y += RH + 2;

    int bw3 = (sw - 2 * 6) / 3;
    MoveWindow(g_btnAdd, SC(sx), SC(y), SC(bw3), SC(30), TRUE);
    MoveWindow(g_btnSave, SC(sx + bw3 + 6), SC(y), SC(bw3), SC(30), TRUE);
    MoveWindow(g_btnDel, SC(sx + 2 * (bw3 + 6)), SC(y), SC(sw - 2 * (bw3 + 6)), SC(30), TRUE);
    y += 30;

    /* 底部提示：窗口够高才显示，避免和上面的按钮挤在一起 */
    int hy = H - 28;
    if (hy >= y + 8) {
        MoveWindow(g_lblHint, SC(sx), SC(hy), SC(sw), SC(18), TRUE);
        ShowWindow(g_lblHint, SW_SHOW);
    } else {
        ShowWindow(g_lblHint, SW_HIDE);
    }

    /* ---- 右侧内容区：标题行 / 筛选栏 / 列表或图表 / 运行日志 / 状态行 ---- */
    int cx = SIDEBAR_W + 1 + 16;
    int cw = W - cx - 16;
    if (cw < 320) cw = 320;

    MoveWindow(g_lblViewTitle, SC(cx), SC(TITLE_H + 12), SC(cw - 200), SC(28), TRUE);
    MoveWindow(g_lblCount, SC(cx + cw - 220), SC(TITLE_H + 15), SC(220), SC(22), TRUE);
    MoveWindow(g_lblViewDesc, SC(cx), SC(TITLE_H + 41), SC(cw), SC(18), TRUE);

    int fy = TITLE_H + 66, fh = 28, fx = cx;
    MoveWindow(g_lblFStation, SC(fx), SC(fy), SC(32), SC(fh), TRUE); fx += 32;
    MoveWindow(g_selStation, SC(fx), SC(fy), SC(116), SC(fh), TRUE); fx += 116 + 14;
    MoveWindow(g_lblFFactor, SC(fx), SC(fy), SC(32), SC(fh), TRUE); fx += 32;
    MoveWindow(g_selFactor, SC(fx), SC(fy), SC(108), SC(fh), TRUE); fx += 108 + 14;
    MoveWindow(g_lblFKey, SC(fx), SC(fy), SC(44), SC(fh), TRUE); fx += 44;
    MoveWindow(g_edKey, SC(fx), SC(fy), SC(180), SC(fh), TRUE); round_child(g_edKey, 6); fx += 180 + 10;
    MoveWindow(g_btnClearFilter, SC(fx), SC(fy), SC(88), SC(fh), TRUE);
    if (g_btnFull) MoveWindow(g_btnFull, SC(fx + 96), SC(fy), SC(88), SC(fh), TRUE);

    int ly = TITLE_H + 102;
    const int statusH = 26, logH = 132, logCapH = 20;
    int logY = H - 38 - logH;
    int listH = (logY - logCapH - 8) - ly;
    if (listH < 80) listH = 80;

    /* 列表与日志做成深色圆角卡片：主窗口 WM_PAINT 画卡片底，子窗口内缩 1px 并做圆角 */
    g_cardList.left = cx; g_cardList.top = ly; g_cardList.right = cx + cw; g_cardList.bottom = ly + listH;
    g_cardLog.left = cx;  g_cardLog.top = logY; g_cardLog.right = cx + cw; g_cardLog.bottom = logY + logH;
    g_hasCards = 1;

    MoveWindow(g_list, SC(cx + 1), SC(ly + 1), SC(cw - 2), SC(listH - 2), TRUE);
    round_child(g_list, 9);
    MoveWindow(g_chart, SC(cx), SC(ly), SC(cw), SC(listH), TRUE);
    if (g_lblEmpty) {
        MoveWindow(g_lblEmpty, SC(cx + 1), SC(ly + 1), SC(cw - 2), SC(listH - 2), TRUE);
        round_child(g_lblEmpty, 9);
    }
    MoveWindow(g_lblLogCap, SC(cx), SC(logY - logCapH), SC(cw), SC(logCapH - 2), TRUE);
    MoveWindow(g_log, SC(cx + 1), SC(logY + 1), SC(cw - 2), SC(logH - 2), TRUE);
    round_child(g_log, 9);
    MoveWindow(g_status, SC(cx), SC(H - statusH - 2), SC(cw), SC(22), TRUE);

    /* 自绘标题栏右上角三个窗口按钮的命中区域（物理坐标） */
    int tbw = SC(46), tbh = SC(TITLE_H);
    g_rCloseP.left = rc.right - tbw;     g_rCloseP.top = 0; g_rCloseP.right = rc.right;         g_rCloseP.bottom = tbh;
    g_rMaxP.left = rc.right - 2 * tbw;   g_rMaxP.top = 0;   g_rMaxP.right = rc.right - tbw;     g_rMaxP.bottom = tbh;
    g_rMinP.left = rc.right - 3 * tbw;   g_rMinP.top = 0;   g_rMinP.right = rc.right - 2 * tbw; g_rMinP.bottom = tbh;

    if (hwnd) InvalidateRect(hwnd, NULL, FALSE);
}

/* ---------------- 实时演示：每 3 秒从 CSV 推送一批数据 ---------------- */

/* 把“同一时间戳的记录”算作一批，返回总批次数 */
static int live_count_batches(const EnvDataset *ds)
{
    int batches = 0;
    for (size_t i = 0; i < ds->count; ) {
        batches++;
        size_t j = i + 1;
        while (j < ds->count && wcscmp(ds->data[j].datetime, ds->data[i].datetime) == 0) j++;
        i = j;
    }
    return batches;
}

/* 按钮文字与状态：实时演示 / 暂停演示 / 继续演示，停止按钮仅演示中可用 */
static void live_update_ui(void)
{
    if (g_btnLive) {
        const wchar_t *t = (g_liveState == 1) ? L"暂停演示" : (g_liveState == 2 ? L"继续演示" : L"实时演示");
        SetWindowTextW(g_btnLive, t);
        InvalidateRect(g_btnLive, NULL, FALSE);
    }
    if (g_btnLiveStop) {
        EnableWindow(g_btnLiveStop, g_liveState != 0);
        InvalidateRect(g_btnLiveStop, NULL, FALSE);
    }
    update_status();
    if (g_chart) InvalidateRect(g_chart, NULL, FALSE);
    if (g_bigWnd) InvalidateRect(g_bigWnd, NULL, FALSE);
}

/* 在整份实时数据里找“最值得关注”的一组：超标次数最多，其次峰值 / 限值比最大 */
static int live_pick_focus(wchar_t *stOut, wchar_t *fcOut)
{
    stOut[0] = 0;
    fcOut[0] = 0;
    EnvStat *stats = NULL;
    size_t n = env_compute_stats(&g_liveSrc, &stats);
    int have = 0;
    double best = -1.0;
    size_t bi = 0;
    for (size_t i = 0; i < n; i++) {
        if (stats[i].limit < 0.0) continue;
        double score = (double)stats[i].exceed * 1000.0 + stats[i].max / stats[i].limit;
        if (!have || score > best) { best = score; bi = i; have = 1; }
    }
    if (have) {
        env_copy_w(stOut, ENV_MAX_STATION, stats[bi].station);
        env_copy_w(fcOut, ENV_MAX_FACTOR, stats[bi].factor);
    }
    env_free_stats(stats);
    return have;
}

/* 推送一批后刷新：重算统计（保留选中的分组）、必要时重建筛选下拉、刷新当前视图 */
static void live_refresh(void)
{
    wchar_t selSt[ENV_MAX_STATION] = L"", selFc[ENV_MAX_FACTOR] = L"";
    int hadSel = (g_selStat >= 0 && (size_t)g_selStat < g_nstats);
    if (hadSel) {
        env_copy_w(selSt, ENV_MAX_STATION, g_stats[g_selStat].station);
        env_copy_w(selFc, ENV_MAX_FACTOR, g_stats[g_selStat].factor);
    }

    if (g_stats) { env_free_stats(g_stats); g_stats = NULL; g_nstats = 0; }
    g_nstats = env_compute_stats(&g_ds, &g_stats);
    g_nstations = 0;
    for (size_t i = 0; i < g_nstats; i++) {
        if (i == 0 || wcscmp(g_stats[i].station, g_stats[i - 1].station) != 0) g_nstations++;
    }

    if (hadSel) {
        g_selStat = -1;
        for (size_t i = 0; i < g_nstats; i++) {
            if (wcscmp(g_stats[i].station, selSt) == 0 && wcscmp(g_stats[i].factor, selFc) == 0) {
                g_selStat = (int)i;
                break;
            }
        }
    }

    /* 只有出现新站点 / 新因子时才重建下拉框，避免每次刷新打断用户操作 */
    int needCombo = 0;
    size_t from = g_ds.count > (size_t)g_liveLastCount ? g_ds.count - (size_t)g_liveLastCount : 0;
    for (size_t i = from; i < g_ds.count && !needCombo; i++) {
        if (SendMessageW(g_cbStation, CB_FINDSTRINGEXACT, (WPARAM)-1, (LPARAM)g_ds.data[i].station) == CB_ERR ||
            SendMessageW(g_cbFactor, CB_FINDSTRINGEXACT, (WPARAM)-1, (LPARAM)g_ds.data[i].factor) == CB_ERR)
            needCombo = 1;
    }
    if (needCombo) {
        g_refreshing = 1;
        fill_filter_combo(g_cbStation, g_fStation, 1);
        fill_filter_combo(g_cbFactor, g_fFactor, 0);
        g_refreshing = 0;
    }
    update_select_labels();
    refresh_list();
    update_status();
    if (is_detail() && g_selRec >= 0) restore_detail_selection();
}

/* 结束演示：停掉定时器、释放剩余数据，按钮恢复为【实时演示】 */
static void live_finish(void)
{
    if (g_liveState == 0) return;
    KillTimer(g_hwnd, IDT_LIVE);
    KillTimer(g_hwnd, IDT_PULSE);
    g_liveState = 0;
    g_livePulse = 0;
    env_dataset_free(&g_liveSrc);
    env_dataset_init(&g_liveSrc);
    g_livePos = 0;
    live_update_ui();
    log_printf(L"【实时演示】全部推送完成：共 %d 批 / %u 条记录。\r\n", g_liveBatch, (unsigned)g_ds.count);
}

/* 推送下一批：同一时间戳的记录一次入库，然后刷新界面并写日志 */
static void live_push_batch(void)
{
    if (g_liveState == 0) return;
    if (!g_liveSrc.data || g_livePos >= g_liveSrc.count) {
        live_finish();
        return;
    }

    size_t start = g_livePos;
    const wchar_t *ts = g_liveSrc.data[start].datetime;
    size_t end = start;
    while (end < g_liveSrc.count && wcscmp(g_liveSrc.data[end].datetime, ts) == 0) end++;

    size_t added = 0, exnew = 0;
    for (size_t i = start; i < end; i++) {
        const EnvRecord *r = &g_liveSrc.data[i];
        if (env_ds_push(&g_ds, r->station, r->datetime, r->factor, r->value, r->src_line, g_liveFile) != 0) break;
        added++;
        double lim = env_limit_of(r->factor);
        if (lim >= 0.0 && r->value > lim) exnew++;
    }
    g_livePos = end;
    g_liveBatch++;
    g_liveLastCount = (int)added;

    live_refresh();
    log_printf(L"【实时】第 %d/%d 批 ｜ %ls ｜ 新增 %u 条（超标 %u）｜ 累计 %u 条\r\n",
               g_liveBatch, g_liveTotal, ts, (unsigned)added, (unsigned)exnew, (unsigned)g_ds.count);

    if (g_livePos >= g_liveSrc.count) live_finish();   /* 最后一批推完立即收尾 */
}

/* 载入实时演示文件并开始推送；ask=1 且已有数据时会先确认清空。成功返回 1 */
static int live_begin(HWND hwnd, const wchar_t *path, int ask)
{
    if (!path || !path[0]) return 0;
    EnvDataset src;
    EnvIssues iss;
    env_dataset_init(&src);
    env_issues_init(&iss);
    wchar_t err[1024];
    err[0] = 0;
    int rc = env_load_csv(path, &src, &iss, err, 1024);
    if (rc != 0) {
        MessageBoxW(hwnd, err, L"实时演示", MB_OK | MB_ICONWARNING);
        log_printf(L"【实时演示】无法载入 %ls：%ls\r\n", path, err);
        env_dataset_free(&src);
        env_issues_free(&iss);
        return 0;
    }
    if (src.count == 0) {
        MessageBoxW(hwnd, L"该文件里没有有效记录，无法开始实时演示。", L"实时演示", MB_OK | MB_ICONINFORMATION);
        env_dataset_free(&src);
        env_issues_free(&iss);
        return 0;
    }
    if (ask && g_ds.count > 0) {
        wchar_t q[300];
        swprintf(q, 300, L"开始实时演示会清空当前已有的 %u 条记录和日志，是否继续？", (unsigned)g_ds.count);
        q[299] = 0;
        if (MessageBoxW(hwnd, q, L"实时演示", MB_YESNO | MB_ICONQUESTION) != IDYES) {
            env_dataset_free(&src);
            env_issues_free(&iss);
            return 0;
        }
    }

    /* 停止旧的演示与动画，清空当前数据与筛选 */
    KillTimer(hwnd, IDT_LIVE);
    KillTimer(hwnd, IDT_PULSE);
    g_liveState = 0;
    g_livePulse = 0;
    g_selRec = -1;
    g_selStat = -1;
    g_sortCol = -1;
    g_sortAsc = 1;
    env_dataset_free(&g_ds);
    env_dataset_init(&g_ds);
    env_issues_free(&g_issues);
    env_issues_init(&g_issues);
    g_refreshing = 1;
    SendMessageW(g_cbStation, CB_SETCURSEL, 0, 0);
    SendMessageW(g_cbFactor, CB_SETCURSEL, 0, 0);
    SetWindowTextW(g_edKey, L"");
    g_refreshing = 0;
    g_fStation[0] = 0;
    g_fFactor[0] = 0;
    g_fKey[0] = 0;

    env_dataset_free(&g_liveSrc);
    g_liveSrc = src;                 /* 接管 src 的数据 */
    const wchar_t *fname = wcsrchr(path, L'\\');
    if (!fname) fname = wcsrchr(path, L'/');
    fname = fname ? fname + 1 : path;
    env_copy_w(g_liveFile, ENV_MAX_PATH, fname);
    g_livePos = 0;
    g_liveBatch = 0;
    g_liveTotal = live_count_batches(&g_liveSrc);

    SetWindowTextW(g_log, L"");
    log_printf(L"──── 实时演示开始 ────\r\n");
    log_printf(L"【实时演示】已载入 %ls：共 %u 条有效记录，按时间戳分成 %d 批，每 3 秒推送一批。\r\n",
               fname, (unsigned)g_liveSrc.count, g_liveTotal);
    if (iss.count > 0) log_printf(L"    （文件中有 %u 条问题数据已跳过）\r\n", (unsigned)iss.count);
    env_issues_free(&iss);

    g_liveState = 1;
    g_liveLastCount = 0;
    live_push_batch();               /* 立即推送第一批，界面马上有数据 */

    /* 自动把筛选切到整份数据里超标最多的一组，让趋势图有内容可看 */
    wchar_t fst[ENV_MAX_STATION], ffc[ENV_MAX_FACTOR];
    if (live_pick_focus(fst, ffc)) {
        int si = (int)SendMessageW(g_cbStation, CB_FINDSTRINGEXACT, (WPARAM)-1, (LPARAM)fst);
        int fi = (int)SendMessageW(g_cbFactor, CB_FINDSTRINGEXACT, (WPARAM)-1, (LPARAM)ffc);
        if (si != CB_ERR && fi != CB_ERR) {
            SendMessageW(g_cbStation, CB_SETCURSEL, (WPARAM)si, 0);
            SendMessageW(g_cbFactor, CB_SETCURSEL, (WPARAM)fi, 0);
            env_copy_w(g_fStation, ENV_MAX_STATION, fst);
            env_copy_w(g_fFactor, ENV_MAX_FACTOR, ffc);
            update_select_labels();
        }
    }
    /* 切到趋势图：数据每 3 秒长一点，曲线动态增长 */
    if (g_view != VIEW_CHART) {
        SendMessageW(g_nav, LB_SETCURSEL, VIEW_CHART, 0);
        on_nav_changed(VIEW_CHART);
    } else {
        refresh_list();
    }
    if (g_liveState == 1) {
        SetTimer(hwnd, IDT_LIVE, 3000, NULL);
        SetTimer(hwnd, IDT_PULSE, 420, NULL);
    }
    live_update_ui();
    if (fst[0]) {
        log_printf(L"【实时演示】自动选中超标最多的一组：%ls · %ls；可随时【暂停演示】/【停止】。\r\n", fst, ffc);
    }
    return 1;
}

/* 点【实时演示】：停止状态选文件开始；运行中暂停；暂停中继续 */
static void on_live_button(HWND hwnd)
{
    if (g_liveState == 1) {              /* 运行中 → 暂停 */
        KillTimer(hwnd, IDT_LIVE);
        KillTimer(hwnd, IDT_PULSE);
        g_liveState = 2;
        g_livePulse = 0;
        live_update_ui();
        log_printf(L"【实时演示】已暂停：第 %d / %d 批（累计 %u 条）。点【继续演示】接着推送。\r\n",
                   g_liveBatch, g_liveTotal, (unsigned)g_ds.count);
        return;
    }
    if (g_liveState == 2) {              /* 暂停中 → 继续 */
        g_liveState = 1;
        SetTimer(hwnd, IDT_LIVE, 3000, NULL);
        SetTimer(hwnd, IDT_PULSE, 420, NULL);
        live_update_ui();
        log_printf(L"【实时演示】继续推送：从第 %d / %d 批开始。\r\n", g_liveBatch, g_liveTotal);
        return;
    }

    wchar_t path[ENV_MAX_PATH];
    path[0] = 0;
    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hwnd;
    ofn.lpstrFilter = L"CSV 数据文件 (*.csv)\0*.csv\0所有文件 (*.*)\0*.*\0\0";
    ofn.lpstrFile = path;
    ofn.nMaxFile = ENV_MAX_PATH;
    ofn.lpstrTitle = L"选择实时演示用的 CSV 数据（按时间戳每 3 秒推送一批）";
    ofn.lpstrDefExt = L"csv";
    ofn.Flags = OFN_EXPLORER | OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY;
    if (!GetOpenFileNameW(&ofn)) return;
    live_begin(hwnd, path, 1);
}

static void on_live_stop(HWND hwnd)
{
    if (g_liveState == 0) return;
    KillTimer(hwnd, IDT_LIVE);
    KillTimer(hwnd, IDT_PULSE);
    g_liveState = 0;
    g_livePulse = 0;
    env_dataset_free(&g_liveSrc);
    env_dataset_init(&g_liveSrc);
    g_livePos = 0;
    live_update_ui();
    log_printf(L"【实时演示】已停止：已推送 %d / %d 批，%u 条记录保留在数据集中。\r\n",
               g_liveBatch, g_liveTotal, (unsigned)g_ds.count);
}

/* ---------------- 导入逻辑 ---------------- */

static void do_import(HWND hwnd, const wchar_t **paths, int nfiles)
{
    if (nfiles <= 0) return;

    size_t rec_before = g_ds.count;
    size_t iss_before = g_issues.count;
    wchar_t *failmsg = (wchar_t *)calloc(8192, sizeof(wchar_t));
    int okfiles = 0, failfiles = 0;

    log_printf(L"──── 导入开始（共 %d 个文件） ────\r\n", nfiles);
    for (int i = 0; i < nfiles; i++) {
        const wchar_t *path = paths[i];
        const wchar_t *fname = wcsrchr(path, L'\\');
        if (!fname) fname = wcsrchr(path, L'/');
        fname = fname ? fname + 1 : path;

        size_t before = g_ds.count;
        size_t ib = g_issues.count;
        wchar_t err[1024];
        err[0] = 0;

        int rc = env_load_csv(path, &g_ds, &g_issues, err, 1024);
        if (rc != 0) {
            failfiles++;
            log_printf(L"【导入失败】%ls\r\n   %ls\r\n", fname, err);
            if (failmsg && wcslen(failmsg) + wcslen(err) + wcslen(fname) + 64 < 8000) {
                env_str_append(failmsg, 8192, L"\r\n● ");
                env_str_append(failmsg, 8192, fname);
                env_str_append(failmsg, 8192, L"：\r\n");
                env_str_append(failmsg, 8192, err);
                env_str_append(failmsg, 8192, L"\r\n");
            }
        } else {
            okfiles++;
            size_t added = g_ds.count - before;
            size_t skipped = g_issues.count - ib;
            log_printf(L"【已导入】%ls：新增 %u 条有效记录，跳过 %u 条问题数据。\r\n",
                       fname, (unsigned)added, (unsigned)skipped);
            if (added == 0 && skipped == 0) {
                log_printf(L"    （该文件只有表头，没有数据行）\r\n");
            }
            for (size_t k = ib; k < g_issues.count; k++) {
                log_printf(L"    · %ls\r\n", g_issues.data[k].msg);
            }
        }
    }

    log_printf(L"──── 本次导入结束：成功 %d 个文件，失败 %d 个文件；新增有效记录 %u 条，跳过问题数据 %u 条 ────\r\n\r\n",
               okfiles, failfiles,
               (unsigned)(g_ds.count - rec_before),
               (unsigned)(g_issues.count - iss_before));

    g_selRec = -1;
    g_selStat = -1;
    recompute_and_refresh();

    if (failfiles > 0 && failmsg) {
        wchar_t title[64];
        swprintf(title, 64, L"有 %d 个文件未能导入", failfiles);
        title[63] = 0;
        MessageBoxW(hwnd, failmsg, title, MB_OK | MB_ICONWARNING);
    }
    free(failmsg);
}

/* ---------------- 拖拽导入（WM_DROPFILES） ---------------- */

static void on_drop(HWND hwnd, HDROP hd)
{
    UINT total = DragQueryFileW(hd, 0xFFFFFFFFu, NULL, 0);
    if (total == 0) { DragFinish(hd); return; }
    const UINT MAXD = 256;
    if (total > MAXD) total = MAXD;

    wchar_t *buf = (wchar_t *)calloc((size_t)total * ENV_MAX_PATH, sizeof(wchar_t));
    const wchar_t **paths = (const wchar_t **)calloc((size_t)total, sizeof(wchar_t *));
    if (!buf || !paths) {
        free(buf);
        free(paths);
        DragFinish(hd);
        MessageBoxW(hwnd, L"内存不足，无法导入拖入的文件。", L"拖拽导入", MB_OK | MB_ICONWARNING);
        return;
    }

    int n = 0;
    for (UINT i = 0; i < total; i++) {
        wchar_t *dst = buf + (size_t)n * ENV_MAX_PATH;
        if (DragQueryFileW(hd, i, dst, ENV_MAX_PATH) == 0) continue;
        dst[ENV_MAX_PATH - 1] = 0;
        paths[n++] = dst;
    }
    DragFinish(hd);

    if (n > 0) {
        log_printf(L"──── 拖拽导入：%d 个文件 ────\r\n", n);
        do_import(hwnd, paths, n);
    }
    free(paths);
    free(buf);
}

/* 子控件本身不处理拖放，统一把 WM_DROPFILES 转发给主窗口（拖到列表、日志、按钮上都算数） */
static LRESULT CALLBACK drop_fwd_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref)
{
    (void)id;
    (void)ref;
    if (msg == WM_DROPFILES) {
        SendMessageW(g_hwnd, WM_DROPFILES, wp, lp);
        return 0;
    }
    return DefSubclassProc(h, msg, wp, lp);
}

static BOOL CALLBACK install_drop_proc(HWND h, LPARAM lp)
{
    (void)lp;
    DragAcceptFiles(h, TRUE);
    SetWindowSubclass(h, drop_fwd_proc, 1, 0);
    return TRUE;
}

/* 用系统“打开文件”对话框选 CSV，支持多选 */
static void on_import(HWND hwnd)
{
    const int BUFCAP = 65536;
    wchar_t *buf = (wchar_t *)calloc((size_t)BUFCAP, sizeof(wchar_t));
    if (!buf) return;
    buf[0] = 0;

    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hwnd;
    ofn.lpstrFilter = L"CSV 数据文件 (*.csv)\0*.csv\0文本文件 (*.txt)\0*.txt\0所有文件 (*.*)\0*.*\0\0";
    ofn.lpstrFile = buf;
    ofn.nMaxFile = BUFCAP;
    ofn.lpstrTitle = L"选择要导入的环境监测数据（按住 Ctrl 或 Shift 可多选）";
    ofn.lpstrDefExt = L"csv";
    ofn.Flags = OFN_ALLOWMULTISELECT | OFN_EXPLORER | OFN_FILEMUSTEXIST |
                OFN_PATHMUSTEXIST | OFN_HIDEREADONLY;

    if (!GetOpenFileNameW(&ofn)) { free(buf); return; }

    const int MAXF = 256;
    wchar_t *files = (wchar_t *)calloc((size_t)MAXF * ENV_MAX_PATH, sizeof(wchar_t));
    const wchar_t **ptrs = (const wchar_t **)calloc((size_t)MAXF, sizeof(wchar_t *));
    if (!files || !ptrs) { free(files); free(ptrs); free(buf); return; }

    int nfiles = 0;
    wchar_t *p = buf + wcslen(buf) + 1;
    if (*p == L'\0') {
        /* 只选了一个文件：buf 里就是完整路径 */
        env_copy_w(files, ENV_MAX_PATH, buf);
        nfiles = 1;
    } else {
        /* 多选：buf = 目录 \0 文件1 \0 文件2 \0 ... \0\0 */
        const wchar_t *dir = buf;
        while (*p && nfiles < MAXF) {
            wchar_t *dst = files + (size_t)nfiles * ENV_MAX_PATH;
            swprintf(dst, ENV_MAX_PATH, L"%ls\\%ls", dir, p);
            dst[ENV_MAX_PATH - 1] = 0;
            ptrs[nfiles] = dst;
            nfiles++;
            p += wcslen(p) + 1;
        }
    }
    if (nfiles == 1) ptrs[0] = files;
    free(buf);

    do_import(hwnd, ptrs, nfiles);
    free(files);
    free(ptrs);
}

/* ---------------- 导出 ---------------- */

static void on_export(HWND hwnd, int which)   /* which: 0 统计报表, 1 超标明细 */
{
    if (g_ds.count == 0) {
        MessageBoxW(hwnd, which == 0
                        ? L"还没有可导出的统计数据。\r\n请先导入 CSV 文件或手动添加记录。"
                        : L"还没有可导出的超标明细。\r\n请先导入 CSV 文件或手动添加记录。",
                    L"提示", MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (which == 1) {
        size_t nex = 0;
        for (size_t i = 0; i < g_ds.count; i++) {
            double lim = env_limit_of(g_ds.data[i].factor);
            if (lim >= 0.0 && g_ds.data[i].value > lim) nex++;
        }
        if (nex == 0) {
            MessageBoxW(hwnd, L"当前没有超标记录，无需导出超标明细。",
                        L"提示", MB_OK | MB_ICONINFORMATION);
            return;
        }
    }

    wchar_t path[ENV_MAX_PATH];
    env_copy_w(path, ENV_MAX_PATH, which == 0 ? L"环境监测统计报表.csv" : L"超标明细.csv");

    OPENFILENAMEW ofn;
    memset(&ofn, 0, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hwnd;
    ofn.lpstrFilter = L"CSV 文件 (*.csv)\0*.csv\0所有文件 (*.*)\0*.*\0\0";
    ofn.lpstrFile = path;
    ofn.nMaxFile = ENV_MAX_PATH;
    ofn.lpstrDefExt = L"csv";
    ofn.lpstrTitle = which == 0 ? L"导出统计报表" : L"导出超标明细";
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_EXPLORER | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY;

    if (!GetSaveFileNameW(&ofn)) return;

    wchar_t err[1024];
    err[0] = 0;
    int rc = (which == 0)
        ? env_export_report_csv(path, g_stats, g_nstats, err, 1024)
        : env_export_exceed_csv(path, &g_ds, err, 1024);

    if (rc != 0) {
        MessageBoxW(hwnd, err, L"导出失败", MB_OK | MB_ICONERROR);
        log_printf(L"【导出失败】%ls\r\n   %ls\r\n", path, err);
        return;
    }

    wchar_t msg[700];
    swprintf(msg, 700, L"已导出：\r\n%ls", path);
    msg[699] = 0;
    MessageBoxW(hwnd, msg, L"导出成功", MB_OK | MB_ICONINFORMATION);
    log_printf(L"【已导出】%ls\r\n", path);
}

/* ---------------- 清空 ---------------- */

static void on_clear(HWND hwnd)
{
    if (g_ds.count == 0 && g_issues.count == 0) return;
    if (MessageBoxW(hwnd, L"确定要清空所有已导入的数据和运行日志吗？", L"清空确认",
                    MB_YESNO | MB_ICONQUESTION) != IDYES) {
        return;
    }
    if (g_liveState != 0) {
        KillTimer(hwnd, IDT_LIVE);
        KillTimer(hwnd, IDT_PULSE);
        g_liveState = 0;
        g_livePulse = 0;
        env_dataset_free(&g_liveSrc);
        env_dataset_init(&g_liveSrc);
        g_livePos = 0;
        live_update_ui();
    }
    g_selRec = -1;
    g_selStat = -1;
    env_dataset_free(&g_ds);
    env_dataset_init(&g_ds);
    env_issues_free(&g_issues);
    env_issues_init(&g_issues);
    /* 筛选条件一并复位 */
    g_refreshing = 1;
    SendMessageW(g_cbStation, CB_SETCURSEL, 0, 0);
    SendMessageW(g_cbFactor, CB_SETCURSEL, 0, 0);
    SetWindowTextW(g_edKey, L"");
    g_refreshing = 0;
    g_fStation[0] = 0;
    g_fFactor[0] = 0;
    g_fKey[0] = 0;
    update_select_labels();
    recompute_and_refresh();
    SetWindowTextW(g_log, L"");
    show_help_text();
}

/* ---------------- 手动录入 ---------------- */

static void on_add(HWND hwnd)
{
    wchar_t st[128], tm[128], fc[128], vs[128];
    st[0] = tm[0] = fc[0] = vs[0] = 0;
    GetWindowTextW(g_edStation, st, 128);
    GetWindowTextW(g_edTime, tm, 128);
    GetWindowTextW(g_edFactor, fc, 128);
    GetWindowTextW(g_edValue, vs, 128);

    double v = 0.0;
    if (!env_parse_number(vs, &v)) {
        MessageBoxW(hwnd, L"数值不是有效数字。\r\n请输入不小于 0 的数字，例如 68.5。",
                    L"输入有误", MB_OK | MB_ICONWARNING);
        SetFocus(g_edValue);
        SendMessageW(g_edValue, EM_SETSEL, 0, -1);
        return;
    }

    wchar_t err[256];
    err[0] = 0;
    if (env_add_record(&g_ds, st, tm, fc, v, err, 256) != 0) {
        MessageBoxW(hwnd, err, L"输入有误", MB_OK | MB_ICONWARNING);
        return;
    }

    wchar_t vt[48];
    env_fmt_num(v, vt, 48);
    log_printf(L"【手动添加】站点：%ls ｜ 时间：%ls ｜ 因子：%ls ｜ 数值：%ls\r\n", st, tm, fc, vt);
    if (env_limit_of(fc) < 0.0) {
        log_printf(L"    （因子“%ls”不在国标限值表内，该记录不参与超标判定）\r\n", fc);
    }
    SetWindowTextW(g_edValue, L"");
    SetFocus(g_edValue);
    g_selRec = -1;
    recompute_and_refresh();
}

/* ---------------- 修改 / 删除（记录明细视图） ---------------- */

static void on_save(HWND hwnd)
{
    if (!is_detail()) {
        MessageBoxW(hwnd, L"修改记录需先切换到记录明细：\r\n请在左侧【功能】列表点【记录明细】→ 选中一条记录 → 改完点【保存修改】。",
                    L"提示", MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (g_selRec < 0 || (size_t)g_selRec >= g_ds.count) {
        MessageBoxW(hwnd, L"请先在明细列表中选中一条要修改的记录。\r\n选中后，该记录会显示在左侧录入栏中。",
                    L"提示", MB_OK | MB_ICONINFORMATION);
        return;
    }

    wchar_t st[128], tm[128], fc[128], vs[128];
    st[0] = tm[0] = fc[0] = vs[0] = 0;
    GetWindowTextW(g_edStation, st, 128);
    GetWindowTextW(g_edTime, tm, 128);
    GetWindowTextW(g_edFactor, fc, 128);
    GetWindowTextW(g_edValue, vs, 128);

    double v = 0.0;
    if (!env_parse_number(vs, &v)) {
        MessageBoxW(hwnd, L"数值不是有效数字。\r\n请输入不小于 0 的数字，例如 68.5。",
                    L"输入有误", MB_OK | MB_ICONWARNING);
        SetFocus(g_edValue);
        SendMessageW(g_edValue, EM_SETSEL, 0, -1);
        return;
    }

    size_t idx = (size_t)g_selRec;
    wchar_t err[256];
    err[0] = 0;
    if (env_update_record(&g_ds, idx, st, tm, fc, v, err, 256) != 0) {
        MessageBoxW(hwnd, err, L"修改失败", MB_OK | MB_ICONWARNING);
        return;
    }

    const EnvRecord *r = &g_ds.data[idx];
    wchar_t vt[48];
    env_fmt_num(r->value, vt, 48);
    log_printf(L"【已修改】第 %u 条：站点 %ls ｜ 时间 %ls ｜ 因子 %ls ｜ 数值 %ls\r\n",
               (unsigned)(idx + 1), r->station, r->datetime, r->factor, vt);
    if (env_limit_of(r->factor) < 0.0) {
        log_printf(L"    （因子“%ls”不在国标限值表内，该记录不参与超标判定）\r\n", r->factor);
    }

    recompute_and_refresh();
    load_record_to_inputs(idx);
    restore_detail_selection();
}

static void on_delete(HWND hwnd)
{
    if (!is_detail()) {
        MessageBoxW(hwnd, L"删除记录需先切换到记录明细：\r\n请在左侧【功能】列表点【记录明细】→ 选中一条记录 → 点【删除选中】。",
                    L"提示", MB_OK | MB_ICONINFORMATION);
        return;
    }
    if (g_selRec < 0 || (size_t)g_selRec >= g_ds.count) {
        MessageBoxW(hwnd, L"请先在明细列表中选中一条要删除的记录。",
                    L"提示", MB_OK | MB_ICONINFORMATION);
        return;
    }

    size_t idx = (size_t)g_selRec;
    const EnvRecord *r = &g_ds.data[idx];
    wchar_t vt[48], q[640];
    env_fmt_num(r->value, vt, 48);
    swprintf(q, 640,
             L"确定删除这条记录吗？\r\n\r\n站点：%ls\r\n时间：%ls\r\n因子：%ls\r\n数值：%ls\r\n\r\n删除后统计报表会重新计算，且无法撤销。",
             r->station, r->datetime, r->factor, vt);
    q[639] = 0;
    if (MessageBoxW(hwnd, q, L"删除确认", MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES) return;

    wchar_t info[260];
    swprintf(info, 260, L"%ls ｜ %ls ｜ %ls ｜ %ls", r->station, r->datetime, r->factor, vt);
    info[259] = 0;

    if (env_delete_record(&g_ds, idx) != 0) {
        MessageBoxW(hwnd, L"删除失败：该记录已不存在（列表可能已变化）。",
                    L"删除失败", MB_OK | MB_ICONWARNING);
        return;
    }
    g_selRec = -1;
    SetWindowTextW(g_edStation, L"");
    SetWindowTextW(g_edTime, L"");
    SetWindowTextW(g_edFactor, L"");
    SetWindowTextW(g_edValue, L"");
    log_printf(L"【已删除】%ls\r\n", info);
    recompute_and_refresh();
}

/* ---------------- 创建控件 ---------------- */

static HWND mk(const wchar_t *cls, const wchar_t *text, DWORD style, DWORD exstyle, int id)
{
    return CreateWindowExW(exstyle, cls, text, style | WS_CHILD | WS_VISIBLE,
                           0, 0, 10, 10, g_hwnd, (HMENU)(INT_PTR)id, g_inst, NULL);
}

static BOOL CALLBACK set_font_proc(HWND h, LPARAM lp)
{
    SendMessageW(h, WM_SETFONT, (WPARAM)lp, TRUE);
    return TRUE;
}

static void init_list_columns(void)
{
    typedef struct { const wchar_t *title; int width; int fmt; } Col;

    /* 统计报表 10 列（总宽 820，默认窗口下不出现横向滚动条） */
    static const Col scol[] = {
        { L"站点",    136, LVCFMT_LEFT  },
        { L"监测因子",  90, LVCFMT_LEFT  },
        { L"样本数",    68, LVCFMT_RIGHT },
        { L"均值",      80, LVCFMT_RIGHT },
        { L"峰值",      80, LVCFMT_RIGHT },
        { L"最小值",    80, LVCFMT_RIGHT },
        { L"限值",      64, LVCFMT_RIGHT },
        { L"超标次数",  84, LVCFMT_RIGHT },
        { L"超标率",    74, LVCFMT_RIGHT },
        { L"状态",      64, LVCFMT_LEFT  },
    };
    /* 记录明细 9 列（总宽 844） */
    static const Col dcol[] = {
        { L"序号",     54, LVCFMT_RIGHT },
        { L"站点",    116, LVCFMT_LEFT  },
        { L"时间",    184, LVCFMT_LEFT  },
        { L"监测因子",  86, LVCFMT_LEFT  },
        { L"数值",     70, LVCFMT_RIGHT },
        { L"限值",     60, LVCFMT_RIGHT },
        { L"状态",     60, LVCFMT_LEFT  },
        { L"来源",    154, LVCFMT_LEFT  },
        { L"行号",     52, LVCFMT_RIGHT },
    };

    /* 站点排名 8 列（总宽 740） */
    static const Col rcol[] = {
        { L"排名",     54, LVCFMT_RIGHT },
        { L"站点",    150, LVCFMT_LEFT  },
        { L"记录数",   78, LVCFMT_RIGHT },
        { L"判定数",   78, LVCFMT_RIGHT },
        { L"超标次数", 90, LVCFMT_RIGHT },
        { L"达标率",   90, LVCFMT_RIGHT },
        { L"最差因子",110, LVCFMT_LEFT  },
        { L"峰值",     90, LVCFMT_RIGHT },
    };

    const Col *tab = scol;
    int ncol = (int)(sizeof(scol) / sizeof(scol[0]));
    if (is_detail()) {
        tab = dcol;
        ncol = (int)(sizeof(dcol) / sizeof(dcol[0]));
    } else if (is_rank()) {
        tab = rcol;
        ncol = (int)(sizeof(rcol) / sizeof(rcol[0]));
    }

    while (ListView_DeleteColumn(g_list, 0)) { }
    for (int i = 0; i < ncol; i++) {
        LVCOLUMNW c;
        memset(&c, 0, sizeof(c));
        c.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_FMT | LVCF_SUBITEM;
        c.fmt = tab[i].fmt;
        c.cx = SC(tab[i].width);
        c.pszText = (LPWSTR)tab[i].title;
        c.iSubItem = i;
        ListView_InsertColumn(g_list, i, &c);
    }
    ListView_SetExtendedListViewStyle(g_list,
        LVS_EX_FULLROWSELECT | LVS_EX_DOUBLEBUFFER);
}

static void create_controls(HWND hwnd)
{
    g_hwnd = hwnd;
    g_brSidebar = CreateSolidBrush(COL_SIDEBAR_BG);
    g_brContent = CreateSolidBrush(COL_CONTENT_BG);
    g_brCard = CreateSolidBrush(COL_CARD);
    g_brField = CreateSolidBrush(COL_FIELD);

    /* ---- 左侧导航栏 ---- */
    g_lblBrand    = mk(L"STATIC", L"环境监测系统", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_BRAND);
    g_lblBrandSub = mk(L"STATIC", L"数据记录与统计分析", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_BRANDSUB);
    g_lblSecView  = mk(L"STATIC", L"功能", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_SEC_VIEW);
    g_nav = mk(L"LISTBOX", L"", WS_TABSTOP | LBS_NOTIFY | LBS_OWNERDRAWFIXED | LBS_HASSTRINGS |
               LBS_NOINTEGRALHEIGHT, 0, IDC_NAV);
    SendMessageW(g_nav, LB_ADDSTRING, 0, (LPARAM)L"统计报表");
    SendMessageW(g_nav, LB_ADDSTRING, 0, (LPARAM)L"记录明细");
    SendMessageW(g_nav, LB_ADDSTRING, 0, (LPARAM)L"趋势图");
    SendMessageW(g_nav, LB_ADDSTRING, 0, (LPARAM)L"站点排名");
    SendMessageW(g_nav, LB_SETCURSEL, 0, 0);

    g_lblSecData = mk(L"STATIC", L"数据", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_SEC_DATA);
    g_btnImport  = mk(L"BUTTON", L"导入 CSV...",  WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_IMPORT);
    g_btnExport  = mk(L"BUTTON", L"导出统计报表", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_EXPORT);
    g_btnExceed  = mk(L"BUTTON", L"导出超标明细", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_EXCEED);
    g_btnClear   = mk(L"BUTTON", L"清空数据",     WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_CLEAR);

    g_lblSecLive = mk(L"STATIC", L"实时演示（3 秒 / 批）", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_SEC_LIVE);
    g_btnLive     = mk(L"BUTTON", L"实时演示", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_LIVE);
    g_btnLiveStop = mk(L"BUTTON", L"停止",     WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_LIVESTOP);
    EnableWindow(g_btnLiveStop, FALSE);

    g_lblSecEdit = mk(L"STATIC", L"手动录入 / 修改", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_SEC_EDIT);
    g_lblStation = mk(L"STATIC", L"站点", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_STATION);
    g_edStation  = mk(L"EDIT", L"", WS_TABSTOP | ES_AUTOHSCROLL, 0, IDC_ED_STATION);
    g_lblTime    = mk(L"STATIC", L"时间", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_TIME);
    g_edTime     = mk(L"EDIT", L"", WS_TABSTOP | ES_AUTOHSCROLL, 0, IDC_ED_TIME);
    g_lblFactor  = mk(L"STATIC", L"因子", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_FACTOR);
    g_edFactor   = mk(L"EDIT", L"", WS_TABSTOP | ES_AUTOHSCROLL, 0, IDC_ED_FACTOR);
    g_lblValue   = mk(L"STATIC", L"数值", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_VALUE);
    g_edValue    = mk(L"EDIT", L"", WS_TABSTOP | ES_AUTOHSCROLL, 0, IDC_ED_VALUE);
    g_btnAdd     = mk(L"BUTTON", L"添加记录", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_ADD);
    g_btnSave    = mk(L"BUTTON", L"保存修改", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_SAVE);
    g_btnDel     = mk(L"BUTTON", L"删除选中", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_DEL);
    g_lblHint    = mk(L"STATIC", L"提示：CSV 可直接拖入窗口", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_HINT);

    /* ---- 右侧内容区：标题行 / 筛选栏 / 列表 / 图表 / 日志 / 状态行 ---- */
    g_lblViewTitle = mk(L"STATIC", L"统计报表", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_VIEWTITLE);
    g_lblViewDesc  = mk(L"STATIC", L"", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_VIEWDESC);
    g_lblCount     = mk(L"STATIC", L"", SS_RIGHT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_COUNT);

    g_lblFStation = mk(L"STATIC", L"站点", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_FSTATION);
    g_cbStation  = mk(L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL, 0, IDC_CB_STATION);
    ShowWindow(g_cbStation, SW_HIDE);    /* 只当数据模型用，界面上显示自绘下拉框 */
    g_selStation = mk(L"BUTTON", L"全部", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_SEL_STATION);
    g_lblFFactor = mk(L"STATIC", L"因子", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_FFACTOR);
    g_cbFactor   = mk(L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL, 0, IDC_CB_FACTOR);
    ShowWindow(g_cbFactor, SW_HIDE);
    g_selFactor  = mk(L"BUTTON", L"全部", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_SEL_FACTOR);
    g_lblFKey    = mk(L"STATIC", L"关键字", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_FKEY);
    g_edKey      = mk(L"EDIT", L"", WS_TABSTOP | ES_AUTOHSCROLL, 0, IDC_ED_FKEY);
    g_btnClearFilter = mk(L"BUTTON", L"清除筛选", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_CLEARFILTER);
    g_btnFull = mk(L"BUTTON", L"全屏展示", WS_TABSTOP | BS_OWNERDRAW, 0, IDC_BTN_FULL);
    ShowWindow(g_btnFull, SW_HIDE);      /* 只在趋势图视图显示 */

    SendMessageW(g_cbStation, CB_ADDSTRING, 0, (LPARAM)L"全部");
    SendMessageW(g_cbStation, CB_SETCURSEL, 0, 0);
    SendMessageW(g_cbFactor, CB_ADDSTRING, 0, (LPARAM)L"全部");
    SendMessageW(g_cbFactor, CB_SETCURSEL, 0, 0);
    SendMessageW(g_edKey, EM_SETCUEBANNER, TRUE, (LPARAM)L"站点 / 因子 / 时间 / 来源");
    SendMessageW(g_edKey, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(8), SC(8)));
    SendMessageW(g_edStation, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(8), SC(8)));
    SendMessageW(g_edTime, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(8), SC(8)));
    SendMessageW(g_edFactor, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(8), SC(8)));
    SendMessageW(g_edValue, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(8), SC(8)));

    SendMessageW(g_edStation, EM_SETCUEBANNER, TRUE, (LPARAM)L"城东站");
    SendMessageW(g_edTime,    EM_SETCUEBANNER, TRUE, (LPARAM)L"2026-03-01 08:00");
    SendMessageW(g_edFactor,  EM_SETCUEBANNER, TRUE, (LPARAM)L"PM2.5");
    SendMessageW(g_edValue,   EM_SETCUEBANNER, TRUE, (LPARAM)L"68.5");

    g_list = CreateWindowExW(0, WC_LISTVIEWW, L"",
                             WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_CLIPSIBLINGS | LVS_REPORT |
                             LVS_SINGLESEL | LVS_SHOWSELALWAYS,
                             0, 0, 10, 10, hwnd, (HMENU)(INT_PTR)IDC_LIST, g_inst, NULL);
    init_list_columns();
    ListView_SetBkColor(g_list, COL_CARD);
    ListView_SetTextBkColor(g_list, COL_CARD);
    ListView_SetTextColor(g_list, COL_ROW_TEXT);
    g_rowImg = ImageList_Create(1, SC(32), ILC_COLOR32, 1, 1);
    if (g_rowImg) ListView_SetImageList(g_list, g_rowImg, LVSIL_SMALL);

    g_log = CreateWindowExW(0, L"EDIT", L"",
                            WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL |
                            ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL,
                            0, 0, 10, 10, hwnd, (HMENU)(INT_PTR)IDC_LOG, g_inst, NULL);
    SendMessageW(g_log, EM_SETMARGINS, EC_LEFTMARGIN | EC_RIGHTMARGIN, MAKELPARAM(SC(10), SC(10)));
    g_lblLogCap = mk(L"STATIC", L"运行日志", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_LBL_LOGCAP);
    g_status = mk(L"STATIC", L"", SS_LEFT | SS_CENTERIMAGE | SS_NOPREFIX, 0, IDC_STATUS);

    /* 趋势图窗口：和列表同一块区域，默认隐藏，切到“趋势图”时显示 */
    g_chart = CreateWindowExW(0, L"EnvChartWnd", L"",
                              WS_CHILD | WS_CLIPSIBLINGS,
                              0, 0, 10, 10, hwnd, (HMENU)(INT_PTR)IDC_CHART, g_inst, NULL);

    /* 空列表提示：盖在列表区域中央，有数据时隐藏；创建后提到 Z 序最上层 */
    g_lblEmpty = CreateWindowExW(0, L"EnvEmptyWnd", L"", WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS,
                                 0, 0, 10, 10, hwnd, (HMENU)(INT_PTR)IDC_LBL_EMPTY, g_inst, NULL);
    SetWindowPos(g_lblEmpty, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);

    /* 字体：正文 14，标题 18 粗，品牌 16 粗，小字 12，按钮强调 14 粗 */
    g_font = CreateFontW(-SC(14), 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                         DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                         CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                         L"Microsoft YaHei UI");
    if (!g_font) g_font = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
    g_fTitle = CreateFontW(-SC(18), 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                           DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                           CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                           L"Microsoft YaHei UI");
    g_fBrand = CreateFontW(-SC(16), 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                           DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                           CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                           L"Microsoft YaHei UI");
    g_fBold = CreateFontW(-SC(14), 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                          DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                          CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                          L"Microsoft YaHei UI");
    g_fSmall = CreateFontW(-SC(12), 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                           DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                           CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                           L"Microsoft YaHei UI");
    g_fChartTitle = CreateFontW(-SC(15), 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                                L"Microsoft YaHei UI");
    g_fChartText = CreateFontW(-SC(11), 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                               DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                               CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE,
                               L"Microsoft YaHei UI");
    EnumChildWindows(hwnd, set_font_proc, (LPARAM)g_font);

    /* 局部字体覆盖：品牌名 / 视图标题 / 各类小字标签 */
    SendMessageW(g_lblBrand, WM_SETFONT, (WPARAM)g_fBrand, TRUE);
    SendMessageW(g_lblViewTitle, WM_SETFONT, (WPARAM)g_fTitle, TRUE);
    HWND smalls[] = { g_lblBrandSub, g_lblSecView, g_lblSecData, g_lblSecLive, g_lblSecEdit, g_lblHint,
                      g_lblViewDesc, g_lblCount, g_lblFStation, g_lblFFactor, g_lblFKey,
                      g_lblLogCap, g_status };
    for (size_t i = 0; i < sizeof(smalls) / sizeof(smalls[0]); i++)
        SendMessageW(smalls[i], WM_SETFONT, (WPARAM)g_fSmall, TRUE);
    SendMessageW(g_nav, LB_SETITEMHEIGHT, 0, SC(NAV_ITEM_H));
    if (g_list) {
        HWND hdr = ListView_GetHeader(g_list);
        if (hdr) {
            disable_theme(hdr);
            SendMessageW(hdr, WM_SETFONT, (WPARAM)g_fBold, TRUE);
            SetWindowSubclass(hdr, header_paint_proc, 3, 0);
        }
    }
    update_select_labels();

    /* 悬停高亮：导航列表与按钮各挂一个子类化过程（拖放转发在 WM_CREATE 里统一安装） */
    SetWindowSubclass(g_nav, nav_hover_proc, 2, 0);
    HWND btns[] = { g_btnImport, g_btnExport, g_btnExceed, g_btnClear,
                    g_btnLive, g_btnLiveStop,
                    g_btnAdd, g_btnSave, g_btnDel, g_btnClearFilter, g_btnFull,
                    g_selStation, g_selFactor };
    for (size_t i = 0; i < sizeof(btns) / sizeof(btns[0]); i++)
        SetWindowSubclass(btns[i], btn_hover_proc, 2, 0);
}

/* ---------------- 自绘下拉框与深色表头 ---------------- */

/* 隐藏的 COMBOBOX 仍是数据模型，这里把当前选中项同步到可见的自绘下拉按钮上 */
static void update_select_labels(void)
{
    for (int pass = 0; pass < 2; pass++) {
        HWND cb = pass == 0 ? g_cbStation : g_cbFactor;
        HWND btn = pass == 0 ? g_selStation : g_selFactor;
        if (!cb || !btn) continue;
        int sel = (int)SendMessageW(cb, CB_GETCURSEL, 0, 0);
        wchar_t text[ENV_MAX_STATION];
        text[0] = 0;
        if (sel >= 0) SendMessageW(cb, CB_GETLBTEXT, (WPARAM)sel, (LPARAM)text);
        text[ENV_MAX_STATION - 1] = 0;
        if (!text[0]) env_copy_w(text, ENV_MAX_STATION, L"全部");
        SetWindowTextW(btn, text);
        InvalidateRect(btn, NULL, FALSE);
    }
}

static void select_pop_close(void)
{
    if (g_selPop) {
        HWND h = g_selPop;
        g_selPop = NULL;
        DestroyWindow(h);
    }
}

static void select_pop_adjust(void)
{
    if (g_popSel < g_popTop) g_popTop = g_popSel;
    if (g_popSel >= g_popTop + g_popVisible) g_popTop = g_popSel - g_popVisible + 1;
    if (g_popTop < 0) g_popTop = 0;
    if (g_popTop > g_popN - g_popVisible) g_popTop = g_popN - g_popVisible;
    if (g_popTop < 0) g_popTop = 0;
}

static void select_pop_commit(int idx)
{
    if (idx < 0 || idx >= g_popN) return;
    HWND cb = g_popWhich == 0 ? g_cbStation : g_cbFactor;
    if (cb) SendMessageW(cb, CB_SETCURSEL, (WPARAM)idx, 0);
    update_select_labels();
    on_filter_changed();
    select_pop_close();
}

static void select_pop_paint(HWND h)
{
    PAINTSTRUCT ps;
    HDC dc = BeginPaint(h, &ps);
    RECT rc;
    GetClientRect(h, &rc);
    HBRUSH bg = CreateSolidBrush(RGB(15, 25, 44));
    FillRect(dc, &rc, bg);
    DeleteObject(bg);
    /* 细描边，避免弹窗和深色背景糊在一起 */
    HPEN bp = CreatePen(PS_SOLID, 1, RGB(54, 76, 116));
    HPEN obp = (HPEN)SelectObject(dc, bp);
    HBRUSH obb = (HBRUSH)SelectObject(dc, GetStockObject(NULL_BRUSH));
    Rectangle(dc, 0, 0, rc.right, rc.bottom);
    SelectObject(dc, obb);
    SelectObject(dc, obp);
    DeleteObject(bp);
    SetBkMode(dc, TRANSPARENT);
    HFONT old = (HFONT)SelectObject(dc, g_font);
    int ih = g_popItemH;
    int top = SC(5);
    for (int k = 0; k < g_popVisible; k++) {
        int idx = g_popTop + k;
        if (idx >= g_popN) break;
        RECT r = { SC(5), top + k * ih + SC(2), rc.right - SC(5), top + k * ih + ih - SC(2) };
        if (idx == g_popSel) round_rect_color(dc, r, SC(6), RGB(24, 48, 86), RGB(24, 48, 86));
        else if (idx == g_popHot) round_rect_color(dc, r, SC(6), RGB(22, 36, 62), RGB(22, 36, 62));
        RECT tr = r;
        tr.left += SC(12);
        tr.right -= SC(28);
        SetTextColor(dc, idx == g_popSel ? RGB(255, 255, 255) : COL_TEXT_DARK);
        DrawTextW(dc, g_popItems[idx], -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
        if (idx == g_popSel) {
            int cx = r.right - SC(18), cy = (r.top + r.bottom) / 2;
            HPEN pen = CreatePen(PS_SOLID, SC(2), COL_ACCENT);
            HPEN op = (HPEN)SelectObject(dc, pen);
            MoveToEx(dc, cx - SC(4), cy, NULL);
            LineTo(dc, cx - SC(1), cy + SC(3));
            LineTo(dc, cx + SC(4), cy - SC(3));
            SelectObject(dc, op);
            DeleteObject(pen);
        }
    }
    SelectObject(dc, old);
    EndPaint(h, &ps);
}

static LRESULT CALLBACK select_pop_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_PAINT:
        select_pop_paint(h);
        return 0;
    case WM_ERASEBKGND:
        return 1;
    case WM_MOUSEMOVE: {
        int my = (short)HIWORD(lp);
        int k = my >= SC(5) ? (my - SC(5)) / g_popItemH : -1;
        if (k >= g_popVisible) k = -1;
        int idx = k >= 0 ? g_popTop + k : -1;
        if (idx >= g_popN) idx = -1;
        if (idx != g_popHot) {
            g_popHot = idx;
            InvalidateRect(h, NULL, FALSE);
        }
        return 0;
    }
    case WM_LBUTTONDOWN: {
        int my = (short)HIWORD(lp);
        int k = my >= SC(5) ? (my - SC(5)) / g_popItemH : -1;
        if (k >= 0 && k < g_popVisible && g_popTop + k < g_popN) {
            select_pop_commit(g_popTop + k);
            return 0;
        }
        select_pop_close();
        return 0;
    }
    case WM_LBUTTONUP:
        return 0;
    case WM_MOUSEWHEEL: {
        int delta = (short)HIWORD(wp);
        if (delta > 0) { if (g_popTop > 0) { g_popTop--; InvalidateRect(h, NULL, FALSE); } }
        else if (delta < 0) { if (g_popTop + g_popVisible < g_popN) { g_popTop++; InvalidateRect(h, NULL, FALSE); } }
        return 0;
    }
    case WM_KEYDOWN:
        if (wp == VK_ESCAPE) { select_pop_close(); return 0; }
        if (wp == VK_RETURN) { select_pop_commit(g_popSel); return 0; }
        if (wp == VK_UP) { if (g_popSel > 0) g_popSel--; select_pop_adjust(); InvalidateRect(h, NULL, FALSE); return 0; }
        if (wp == VK_DOWN) { if (g_popSel + 1 < g_popN) g_popSel++; select_pop_adjust(); InvalidateRect(h, NULL, FALSE); return 0; }
        if (wp == VK_HOME) { g_popSel = 0; select_pop_adjust(); InvalidateRect(h, NULL, FALSE); return 0; }
        if (wp == VK_END) { g_popSel = g_popN - 1; select_pop_adjust(); InvalidateRect(h, NULL, FALSE); return 0; }
        return 0;
    case WM_CAPTURECHANGED:
        if ((HWND)lp != h) select_pop_close();
        return 0;
    case WM_DESTROY:
        if (g_selPop == h) g_selPop = NULL;
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

/* 打开自绘下拉列表：贴着下拉按钮下方弹出，带圆角、阴影、悬停高亮和对勾 */
static void open_select_popup(int which)
{
    select_pop_close();
    HWND cb = which == 0 ? g_cbStation : g_cbFactor;
    HWND btn = which == 0 ? g_selStation : g_selFactor;
    if (!cb || !btn) return;
    int n = (int)SendMessageW(cb, CB_GETCOUNT, 0, 0);
    if (n <= 0) return;
    if (n > 64) n = 64;
    g_popN = n;
    g_popWhich = which;
    g_popSel = (int)SendMessageW(cb, CB_GETCURSEL, 0, 0);
    if (g_popSel < 0 || g_popSel >= n) g_popSel = 0;
    g_popHot = -1;
    for (int i = 0; i < n; i++) {
        g_popItems[i][0] = 0;
        SendMessageW(cb, CB_GETLBTEXT, (WPARAM)i, (LPARAM)g_popItems[i]);
        g_popItems[i][ENV_MAX_STATION - 1] = 0;
    }
    g_popItemH = SC(34);
    g_popVisible = n < 9 ? n : 9;
    g_popTop = 0;
    select_pop_adjust();

    RECT br;
    GetWindowRect(btn, &br);
    int w = br.right - br.left;
    int h = g_popVisible * g_popItemH + SC(10);
    int x = br.left, y = br.bottom + SC(4);
    RECT wa;
    if (!SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0)) {
        wa.left = 0; wa.top = 0; wa.right = 1920; wa.bottom = 1080;
    }
    if (y + h > wa.bottom) y = br.top - h - SC(4);
    if (x + w > wa.right) x = wa.right - w;
    if (x < wa.left) x = wa.left;
    if (y < wa.top) y = wa.top;

    g_selPop = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW, L"EnvSelectPop", L"",
                               WS_POPUP, x, y, w, h, g_hwnd, NULL, g_inst, NULL);
    if (!g_selPop) return;
    HRGN rg = CreateRoundRectRgn(0, 0, w + 1, h + 1, SC(8) * 2, SC(8) * 2);
    if (rg) SetWindowRgn(g_selPop, rg, TRUE);
    ShowWindow(g_selPop, SW_SHOW);
    SetForegroundWindow(g_selPop);
    SetFocus(g_selPop);
    SetCapture(g_selPop);
    InvalidateRect(g_selPop, NULL, FALSE);
    UpdateWindow(g_selPop);
}

/* 深色表头：子类化 Header 自己画（背景、文字、排序三角、列分隔线），不再依赖 custom draw */
static LRESULT CALLBACK header_paint_proc(HWND h, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref)
{
    (void)wp; (void)id; (void)ref;
    if (msg == WM_ERASEBKGND) return 1;
    if (msg == WM_PAINT) {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT rc;
        GetClientRect(h, &rc);
        HBRUSH bg = CreateSolidBrush(RGB(17, 28, 49));
        FillRect(dc, &rc, bg);
        DeleteObject(bg);
        SetBkMode(dc, TRANSPARENT);
        int n = Header_GetItemCount(h);
        HFONT old = (HFONT)SelectObject(dc, g_fBold ? g_fBold : g_font);
        for (int i = 0; i < n; i++) {
            RECT ir;
            if (!Header_GetItemRect(h, i, &ir)) continue;
            wchar_t title[64];
            title[0] = 0;
            HDITEMW hi;
            memset(&hi, 0, sizeof(hi));
            hi.mask = HDI_TEXT | HDI_FORMAT;
            hi.pszText = title;
            hi.cchTextMax = 64;
            Header_GetItem(h, i, &hi);
            SetTextColor(dc, RGB(150, 166, 192));
            RECT tr = ir;
            tr.left += SC(8);
            tr.right -= SC(8);
            if (i == g_sortCol) {
                if (hi.fmt & HDF_RIGHT) tr.left += SC(10);
                else tr.right -= SC(14);
            }
            UINT fmt = DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS;
            if (hi.fmt & HDF_RIGHT) fmt |= DT_RIGHT;
            else if (hi.fmt & HDF_CENTER) fmt |= DT_CENTER;
            else fmt |= DT_LEFT;
            DrawTextW(dc, title, -1, &tr, fmt);
            if (i == g_sortCol) {
                int ax = (hi.fmt & HDF_RIGHT) ? ir.left + SC(4) : ir.right - SC(16);
                int ay = (ir.top + ir.bottom) / 2;
                POINT tri[3];
                if (g_sortAsc) {
                    tri[0].x = ax;         tri[0].y = ay + SC(3);
                    tri[1].x = ax + SC(7); tri[1].y = ay + SC(3);
                    tri[2].x = ax + SC(3); tri[2].y = ay - SC(4);
                } else {
                    tri[0].x = ax;         tri[0].y = ay - SC(4);
                    tri[1].x = ax + SC(7); tri[1].y = ay - SC(4);
                    tri[2].x = ax + SC(3); tri[2].y = ay + SC(3);
                }
                HBRUSH b = CreateSolidBrush(COL_ACCENT);
                HPEN p = CreatePen(PS_SOLID, 1, COL_ACCENT);
                HBRUSH ob = (HBRUSH)SelectObject(dc, b);
                HPEN op = (HPEN)SelectObject(dc, p);
                Polygon(dc, tri, 3);
                SelectObject(dc, ob);
                SelectObject(dc, op);
                DeleteObject(b);
                DeleteObject(p);
            }
            if (i > 0)
                fill_rect_color(dc, ir.left, ir.top + SC(10), SC(1), (ir.bottom - ir.top) - SC(20), COL_CARD_LINE);
        }
        fill_rect_color(dc, 0, rc.bottom - SC(1), rc.right, SC(1), COL_CARD_LINE);
        SelectObject(dc, old);
        EndPaint(h, &ps);
        return 0;
    }
    return DefSubclassProc(h, msg, wp, lp);
}

/* 关闭某个控件的系统主题（表头要完全自绘，开着主题会盖掉自定义背景） */
static void disable_theme(HWND h)
{
    HMODULE u = LoadLibraryW(L"uxtheme.dll");
    if (!u) return;
    typedef HRESULT (WINAPI *PFN_SWT)(HWND, LPCWSTR, LPCWSTR);
    PFN_SWT f = (PFN_SWT)(void *)GetProcAddress(u, "SetWindowTheme");
    if (f) f(h, L"", L"");
    FreeLibrary(u);
}

/* 给标题栏启用深色模式（Win10 1809+ / Win11 生效，旧系统自动忽略） */
static void enable_dark_title(HWND h)
{
    HMODULE d = LoadLibraryW(L"dwmapi.dll");
    if (!d) return;
    typedef HRESULT (WINAPI *PFN_DWM)(HWND, DWORD, LPCVOID, DWORD);
    PFN_DWM f = (PFN_DWM)(void *)GetProcAddress(d, "DwmSetWindowAttribute");
    if (f) {
        BOOL one = TRUE;
        f(h, 20, &one, sizeof(one));
        f(h, 19, &one, sizeof(one));
        int pref = 2;   /* DWMWCP_ROUND：Win11 圆角窗口 */
        f(h, 33, &pref, sizeof(pref));
    }
    FreeLibrary(d);
}

/* ---------------- 窗口过程 ---------------- */

static LRESULT CALLBACK wndproc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp)
{
    switch (msg) {
    case WM_NCCALCSIZE:
        if (wp) {
            /* 去掉系统标题栏，客户区铺满整个窗口；最大化时让出边框宽度避免被屏幕裁掉 */
            NCCALCSIZE_PARAMS *p = (NCCALCSIZE_PARAMS *)lp;
            if (IsZoomed(hwnd)) {
                int fx = GetSystemMetrics(SM_CXFRAME) + GetSystemMetrics(SM_CXPADDEDBORDER);
                int fy = GetSystemMetrics(SM_CYFRAME) + GetSystemMetrics(SM_CXPADDEDBORDER);
                p->rgrc[0].left += fx;
                p->rgrc[0].right -= fx;
                p->rgrc[0].top += fy;
                p->rgrc[0].bottom -= fy;
            }
            return 0;
        }
        break;

    case WM_NCHITTEST: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        RECT wr;
        GetWindowRect(hwnd, &wr);
        POINT c;
        c.x = pt.x - wr.left;
        c.y = pt.y - wr.top;
        if (c.y >= 0 && c.y < SC(TITLE_H)) {
            if (PtInRect(&g_rCloseP, c) || PtInRect(&g_rMaxP, c) || PtInRect(&g_rMinP, c))
                return HTCLIENT;
        }
        LRESULT r = DefWindowProcW(hwnd, WM_NCHITTEST, wp, lp);
        if (r == HTCLIENT && c.y >= 0 && c.y < SC(TITLE_H)) return HTCAPTION;
        return r;
    }

    case WM_MOUSEMOVE: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        int hot = 0;
        if (pt.y >= 0 && pt.y < SC(TITLE_H)) {
            if (PtInRect(&g_rCloseP, pt)) hot = 3;
            else if (PtInRect(&g_rMaxP, pt)) hot = 2;
            else if (PtInRect(&g_rMinP, pt)) hot = 1;
        }
        if (hot != g_titleHot) {
            g_titleHot = hot;
            RECT tr = { 0, 0, SC(3000), SC(TITLE_H) };
            InvalidateRect(hwnd, &tr, FALSE);
        }
        if (hot) {
            TRACKMOUSEEVENT tme;
            tme.cbSize = sizeof(tme);
            tme.dwFlags = TME_LEAVE;
            tme.hwndTrack = hwnd;
            tme.dwHoverTime = 0;
            TrackMouseEvent(&tme);
        }
        return 0;
    }

    case WM_MOUSELEAVE:
        if (g_titleHot) {
            g_titleHot = 0;
            RECT tr = { 0, 0, SC(3000), SC(TITLE_H) };
            InvalidateRect(hwnd, &tr, FALSE);
        }
        return 0;

    case WM_LBUTTONDOWN: {
        POINT pt;
        pt.x = (short)LOWORD(lp);
        pt.y = (short)HIWORD(lp);
        if (pt.y >= 0 && pt.y < SC(TITLE_H)) {
            if (PtInRect(&g_rCloseP, pt)) { PostMessageW(hwnd, WM_CLOSE, 0, 0); return 0; }
            if (PtInRect(&g_rMaxP, pt)) { ShowWindow(hwnd, IsZoomed(hwnd) ? SW_RESTORE : SW_MAXIMIZE); return 0; }
            if (PtInRect(&g_rMinP, pt)) { ShowWindow(hwnd, SW_MINIMIZE); return 0; }
        }
        return 0;
    }

    case WM_CREATE:
        create_controls(hwnd);
        enable_dark_title(hwnd);
        env_dataset_init(&g_ds);
        env_issues_init(&g_issues);
        env_dataset_init(&g_liveSrc);
        /* 主窗口和所有子控件都接受拖入的 CSV 文件 */
        DragAcceptFiles(hwnd, TRUE);
        EnumChildWindows(hwnd, install_drop_proc, 0);
        show_help_text();
        update_status();
        update_view_header();
        layout(hwnd);
        update_edit_buttons();
        update_empty_hint();
        return 0;

    case WM_DROPFILES:
        on_drop(hwnd, (HDROP)wp);
        return 0;

    case WM_ERASEBKGND:
        return 1;               /* 底色统一在 WM_PAINT 里画，避免闪烁 */

    case WM_PAINT:
        paint_main(hwnd);
        return 0;

    case WM_SIZE:
        layout(hwnd);
        return 0;

    case WM_TIMER:
        if (wp == IDT_LIVE) {
            live_push_batch();
            return 0;
        }
        if (wp == IDT_PULSE) {
            if (g_liveState == 1) {
                g_livePulse = (g_livePulse + 1) & 3;
                if (is_chart() && g_chart) InvalidateRect(g_chart, NULL, FALSE);
                if (g_bigWnd) InvalidateRect(g_bigWnd, NULL, FALSE);
            }
            return 0;
        }
        return 0;

    case WM_GETMINMAXINFO: {
        MINMAXINFO *mm = (MINMAXINFO *)lp;
        mm->ptMinTrackSize.x = SC(1120);
        mm->ptMinTrackSize.y = SC(704);
        return 0;
    }

    case WM_COMMAND:
        switch (LOWORD(wp)) {
        case IDC_BTN_IMPORT: on_import(hwnd); return 0;
        case IDC_BTN_EXPORT: on_export(hwnd, 0); return 0;
        case IDC_BTN_EXCEED: on_export(hwnd, 1); return 0;
        case IDC_BTN_CLEAR:  on_clear(hwnd); return 0;
        case IDC_BTN_LIVE:   on_live_button(hwnd); return 0;
        case IDC_BTN_LIVESTOP: on_live_stop(hwnd); return 0;
        case IDC_BTN_ADD:    on_add(hwnd); return 0;
        case IDC_BTN_SAVE:   on_save(hwnd); return 0;
        case IDC_BTN_DEL:    on_delete(hwnd); return 0;
        case IDC_NAV:
            if (HIWORD(wp) == LBN_SELCHANGE)
                on_nav_changed((int)SendMessageW(g_nav, LB_GETCURSEL, 0, 0));
            return 0;
        case IDC_BTN_CLEARFILTER: on_clear_filter(); return 0;
        case IDC_BTN_FULL:   open_big_chart(); return 0;
        case IDC_SEL_STATION:
            if (HIWORD(wp) == BN_CLICKED) open_select_popup(0);
            return 0;
        case IDC_SEL_FACTOR:
            if (HIWORD(wp) == BN_CLICKED) open_select_popup(1);
            return 0;
        case IDC_CB_STATION:
            if (HIWORD(wp) == CBN_SELCHANGE) { on_filter_changed(); update_select_labels(); }
            return 0;
        case IDC_CB_FACTOR:
            if (HIWORD(wp) == CBN_SELCHANGE) { on_filter_changed(); update_select_labels(); }
            return 0;
        case IDC_ED_FKEY:
            if (HIWORD(wp) == EN_CHANGE) on_filter_changed();
            return 0;
        }
        return 0;

    case WM_NOTIFY: {
        NMHDR *nm = (NMHDR *)lp;
        if (nm->idFrom == IDC_LIST) {
            if (nm->code == NM_CUSTOMDRAW) {
                NMLVCUSTOMDRAW *cd = (NMLVCUSTOMDRAW *)lp;
                if (cd->nmcd.dwDrawStage == CDDS_PREPAINT) {
                    return CDRF_NOTIFYITEMDRAW;
                }
                if (cd->nmcd.dwDrawStage == CDDS_ITEMPREPAINT) {
                    /* 选中行统一用白字蓝底：否则超标行的红字压在蓝色选中条上几乎看不清。
                     * 这里直接查 ListView 的选中状态（实测 uItemState 的 CDIS_SELECTED 不可靠）。 */
                    if (ListView_GetItemState(g_list, (int)cd->nmcd.dwItemSpec, LVIS_SELECTED) & LVIS_SELECTED) {
                        cd->clrText = RGB(255, 255, 255);
                        cd->clrTextBk = RGB(37, 99, 235);
                        return CDRF_NEWFONT;
                    }
                    size_t row = (size_t)cd->nmcd.dwItemSpec;
                    int red = 0;
                    if (is_rank()) {
                        if (row < g_rankOrderN) {
                            const RankRow *rk = &g_rank[g_rankOrder[row]];
                            if (rk->exceed > 0) red = 1;
                        }
                    } else if (row < g_orderN) {
                        size_t idx = g_order ? g_order[row] : row;
                        if (is_detail()) {
                            if (idx < g_ds.count) {
                                const EnvRecord *r = &g_ds.data[idx];
                                double lim = env_limit_of(r->factor);
                                if (lim >= 0.0 && r->value > lim) red = 1;
                            }
                        } else if (idx < g_nstats) {
                            const EnvStat *st = &g_stats[idx];
                            if (st->limit >= 0.0 && st->exceed > 0) red = 1;
                        }
                    }
                    if (red) {
                        cd->clrText = COL_ROW_EXCEED_FG;    /* 超标行：浅红字 + 暗红底 */
                        cd->clrTextBk = COL_ROW_EXCEED_BG;
                        return CDRF_NEWFONT;
                    }
                    return CDRF_DODEFAULT;
                }
            } else if (nm->code == LVN_COLUMNCLICK) {
                NMLISTVIEW *lv = (NMLISTVIEW *)lp;
                on_column_click(lv->iSubItem);
                return 0;
            } else if (nm->code == LVN_ITEMCHANGED) {
                NMLISTVIEW *lv = (NMLISTVIEW *)lp;
                if ((lv->uChanged & LVIF_STATE) && !g_refreshing) {
                    int wasSel = (lv->uOldState & LVIS_SELECTED) != 0;
                    int nowSel = (lv->uNewState & LVIS_SELECTED) != 0;
                    if (is_detail()) {
                        if (nowSel && !wasSel) {
                            on_detail_selection(lv->iItem);
                        } else if (wasSel && !nowSel) {
                            if (ListView_GetNextItem(g_list, -1, LVNI_SELECTED) < 0) {
                                g_selRec = -1;     /* 点了空白处，取消保存目标 */
                                update_edit_buttons();
                            }
                        }
                    } else if (!is_rank()) {
                        /* 报表视图：记住选中的分组，趋势图会优先画这一组 */
                        if (nowSel && !wasSel) {
                            if (lv->iItem >= 0 && (size_t)lv->iItem < g_orderN)
                                g_selStat = (int)g_order[lv->iItem];
                        } else if (wasSel && !nowSel) {
                            if (ListView_GetNextItem(g_list, -1, LVNI_SELECTED) < 0)
                                g_selStat = -1;
                        }
                    }
                }
                return 0;
            }
        }
        return 0;
    }

    case WM_CTLCOLORSTATIC: {
        /* 静态标签按所在区域上色：侧栏 / 内容区 / 只读日志（深色卡片） */
        HDC dc = (HDC)wp;
        HWND ctl = (HWND)lp;
        int id = GetDlgCtrlID(ctl);
        if (id == IDC_LOG) {
            SetBkColor(dc, COL_CARD);
            SetTextColor(dc, RGB(170, 184, 208));
            return (LRESULT)g_brCard;
        }
        if (is_sidebar_id(id)) {
            SetBkColor(dc, COL_SIDEBAR_BG);
            COLORREF col = COL_TEXT_GRAY;
            if (id == IDC_LBL_BRAND) col = COL_TEXT_DARK;
            else if (id == IDC_LBL_BRANDSUB || id == IDC_LBL_SEC_VIEW || id == IDC_LBL_SEC_DATA ||
                     id == IDC_LBL_SEC_EDIT || id == IDC_LBL_HINT) col = COL_NAV_SUB;
            SetTextColor(dc, col);
            return (LRESULT)g_brSidebar;
        }
        SetBkColor(dc, COL_CONTENT_BG);
        SetTextColor(dc, (id == IDC_LBL_VIEWTITLE) ? COL_TEXT_DARK : COL_TEXT_GRAY);
        return (LRESULT)g_brContent;
    }

    case WM_CTLCOLOREDIT: {
        HDC dc = (HDC)wp;
        SetBkColor(dc, COL_FIELD);
        SetTextColor(dc, COL_TEXT_DARK);
        return (LRESULT)g_brField;
    }

    case WM_CTLCOLORLISTBOX:
        SetBkColor((HDC)wp, COL_CARD);
        return (LRESULT)g_brCard;

    case WM_DRAWITEM: {
        DRAWITEMSTRUCT *dis = (DRAWITEMSTRUCT *)lp;
        if (dis->CtlType == ODT_LISTBOX && dis->CtlID == IDC_NAV) {
            draw_nav_item(dis);
            return TRUE;
        }
        if (dis->CtlType == ODT_BUTTON) {
            draw_button(dis);
            return TRUE;
        }
        return FALSE;
    }

    case WM_DESTROY:
        KillTimer(hwnd, IDT_LIVE);
        KillTimer(hwnd, IDT_PULSE);
        if (g_selPop) select_pop_close();
        if (g_bigWnd) DestroyWindow(g_bigWnd);
        if (g_rowImg) { ImageList_Destroy(g_rowImg); g_rowImg = NULL; }
        env_dataset_free(&g_ds);
        env_issues_free(&g_issues);
        env_dataset_free(&g_liveSrc);
        env_dataset_init(&g_liveSrc);
        if (g_stats) { env_free_stats(g_stats); g_stats = NULL; }
        free(g_order); g_order = NULL; g_orderN = g_orderCap = 0;
        free(g_rank); g_rank = NULL; g_nrank = g_rankCap = 0;
        free(g_rankOrder); g_rankOrder = NULL; g_rankOrderN = 0;
        chart_fonts_free();
        if (g_font) { DeleteObject(g_font); g_font = NULL; }
        if (g_fTitle) { DeleteObject(g_fTitle); g_fTitle = NULL; }
        if (g_fBrand) { DeleteObject(g_fBrand); g_fBrand = NULL; }
        if (g_fBold) { DeleteObject(g_fBold); g_fBold = NULL; }
        if (g_fSmall) { DeleteObject(g_fSmall); g_fSmall = NULL; }
        if (g_fChartTitle) { DeleteObject(g_fChartTitle); g_fChartTitle = NULL; }
        if (g_fChartText) { DeleteObject(g_fChartText); g_fChartText = NULL; }
        if (g_brSidebar) { DeleteObject(g_brSidebar); g_brSidebar = NULL; }
        if (g_brContent) { DeleteObject(g_brContent); g_brContent = NULL; }
        if (g_brCard) { DeleteObject(g_brCard); g_brCard = NULL; }
        if (g_brField) { DeleteObject(g_brField); g_brField = NULL; }
        PostQuitMessage(0);
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

/* ---------------- 入口 ---------------- */

int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR cmdLine, int nShow)
{
    (void)hPrev;
    (void)cmdLine;
    g_inst = hInst;

    INITCOMMONCONTROLSEX icc;
    icc.dwSize = sizeof(icc);
    icc.dwICC = ICC_LISTVIEW_CLASSES | ICC_STANDARD_CLASSES | ICC_WIN95_CLASSES;
    InitCommonControlsEx(&icc);

    /* 高 DPI：manifest 里声明了 dpiAware，这里按实际 DPI 等比放大字号、控件和窗口，
     * 字由系统按物理像素重新渲染，125% / 150% 缩放下不会发虚 */
    HDC sdc = GetDC(NULL);
    int dpi = sdc ? GetDeviceCaps(sdc, LOGPIXELSX) : 96;
    if (sdc) ReleaseDC(NULL, sdc);
    if (dpi < 96) dpi = 96;
    g_dpi = dpi;

    /* 窗口不能超出工作区，否则高缩放下会被任务栏挡住或超出屏幕 */
    RECT wa;
    if (!SystemParametersInfoW(SPI_GETWORKAREA, 0, &wa, 0)) {
        wa.left = 0; wa.top = 0; wa.right = 1920; wa.bottom = 1080;
    }
    int workW = wa.right - wa.left, workH = wa.bottom - wa.top;
    int maxW = MulDiv(96, workW - 20, 1180);
    int maxH = MulDiv(96, workH - 70, 744);
    int maxD = maxW < maxH ? maxW : maxH;
    if (g_dpi > maxD) g_dpi = maxD;
    if (g_dpi < 96) g_dpi = 96;

    /* 趋势图自绘窗口的窗口类（要收双击消息，加 CS_DBLCLKS） */
    WNDCLASSEXW cc;
    memset(&cc, 0, sizeof(cc));
    cc.cbSize = sizeof(cc);
    cc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    cc.lpfnWndProc = chart_proc;
    cc.hInstance = hInst;
    cc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    cc.lpszClassName = L"EnvChartWnd";
    if (!RegisterClassExW(&cc)) return 1;

    /* 全屏大屏展示窗口的窗口类 */
    WNDCLASSEXW bc;
    memset(&bc, 0, sizeof(bc));
    bc.cbSize = sizeof(bc);
    bc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    bc.lpfnWndProc = big_proc;
    bc.hInstance = hInst;
    bc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    bc.lpszClassName = L"EnvBigWnd";
    if (!RegisterClassExW(&bc)) return 1;

    /* 自绘下拉弹出列表的窗口类（带阴影） */
    WNDCLASSEXW pc;
    memset(&pc, 0, sizeof(pc));
    pc.cbSize = sizeof(pc);
    pc.style = CS_DROPSHADOW;
    pc.lpfnWndProc = select_pop_proc;
    pc.hInstance = hInst;
    pc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    pc.lpszClassName = L"EnvSelectPop";
    if (!RegisterClassExW(&pc)) return 1;

    /* 空列表提示窗口的窗口类 */
    WNDCLASSEXW ec;
    memset(&ec, 0, sizeof(ec));
    ec.cbSize = sizeof(ec);
    ec.style = CS_HREDRAW | CS_VREDRAW;
    ec.lpfnWndProc = empty_proc;
    ec.hInstance = hInst;
    ec.hCursor = LoadCursorW(NULL, IDC_ARROW);
    ec.lpszClassName = L"EnvEmptyWnd";
    if (!RegisterClassExW(&ec)) return 1;

    WNDCLASSEXW wc;
    memset(&wc, 0, sizeof(wc));
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = wndproc;
    wc.hInstance = hInst;
    wc.hIcon = LoadIconW(NULL, IDI_APPLICATION);
    wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)GetStockObject(BLACK_BRUSH);
    wc.lpszClassName = L"EnvMonitorWnd";
    if (!RegisterClassExW(&wc)) return 1;

    int winW = SC(1180), winH = SC(744);
    int nx = wa.left + (workW - winW) / 2;
    int ny = wa.top + (workH - winH) / 2;
    if (nx < wa.left) nx = wa.left;
    if (ny < wa.top) ny = wa.top;
    HWND hwnd = CreateWindowExW(WS_EX_APPWINDOW, L"EnvMonitorWnd", APP_TITLE,
                                WS_POPUP | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX |
                                WS_SYSMENU | WS_CLIPCHILDREN,
                                nx, ny, winW, winH,
                                NULL, NULL, hInst, NULL);
    if (!hwnd) return 1;

    ShowWindow(hwnd, nShow);
    UpdateWindow(hwnd);

    /* 支持命令行直接带 CSV 路径启动：EnvMonitor.exe a.csv b.csv；
     * 加 --live 则直接以实时演示方式打开（每 3 秒推送一批）：EnvMonitor.exe --live data\realtime_stream.csv */
    int argc = 0;
    wchar_t **argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    if (argv && argc > 1) {
        const int MAXA = 64;
        const wchar_t *paths[64];
        const wchar_t *livePath = NULL;
        int n = 0;
        for (int i = 1; i < argc; i++) {
            if (wcscmp(argv[i], L"--live") == 0 && i + 1 < argc) { livePath = argv[++i]; continue; }
            if (n < MAXA) paths[n++] = argv[i];
        }
        if (n > 0) do_import(hwnd, paths, n);
        if (livePath) live_begin(hwnd, livePath, 0);
    }
    if (argv) LocalFree(argv);

    MSG m;
    while (GetMessageW(&m, NULL, 0, 0) > 0) {
        TranslateMessage(&m);
        DispatchMessageW(&m);
    }
    return (int)m.wParam;
}
