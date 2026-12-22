/*
 * data.c —— 公共工具、数据集、数值校验与国标限值
 */
#include "core_internal.h"
#include <windows.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>
#include <stdarg.h>
#include <errno.h>
#include <math.h>

void env_set_err(wchar_t *err, size_t cap, const wchar_t *fmt, ...)
{
    if (!err || cap == 0) return;
    va_list ap;
    va_start(ap, fmt);
    vswprintf(err, cap, fmt, ap);
    err[cap - 1] = 0;
    va_end(ap);
}

void env_copy_w(wchar_t *dst, size_t cap, const wchar_t *src)
{
    if (cap == 0) return;
    wcsncpy(dst, src ? src : L"", cap - 1);
    dst[cap - 1] = 0;
}

void env_str_append(wchar_t *dst, size_t cap, const wchar_t *s)
{
    size_t n = wcslen(dst), m = wcslen(s);
    if (n + 1 >= cap) return;
    if (n + m + 1 > cap) m = cap - n - 1;
    memcpy(dst + n, s, m * sizeof(wchar_t));
    dst[n + m] = 0;
}

/* 空白：半角空格、Tab、换行、BOM、全角空格、不换行空格 */
int env_is_ws(wchar_t c)
{
    return c == L' ' || c == L'\t' || c == L'\r' || c == L'\n' ||
           c == 0xFEFF || c == 0x3000 || c == 0x00A0;
}

/* 数字转文本：最多 4 位小数并去掉末尾多余的 0（75.0000 → 75，62.3500 → 62.35） */
void env_fmt_num(double v, wchar_t *out, size_t cap)
{
    if (cap == 0) return;
    swprintf(out, cap, L"%.4f", v);
    out[cap - 1] = 0;
    wchar_t *dot = wcschr(out, L'.');
    if (dot) {
        wchar_t *e = out + wcslen(out) - 1;
        while (e > dot && *e == L'0') *e-- = 0;
        if (e == dot) *e = 0;
    }
    if (wcscmp(out, L"-0") == 0) env_copy_w(out, cap, L"0");
}

size_t env_trim_to(wchar_t *dst, size_t cap, const wchar_t *src)
{
    if (cap == 0) return 0;
    if (!src) { dst[0] = 0; return 0; }
    size_t a = 0, n = wcslen(src);
    while (a < n && env_is_ws(src[a])) a++;
    while (n > a && env_is_ws(src[n - 1])) n--;
    size_t m = n - a;
    if (m >= cap) m = cap - 1;
    memmove(dst, src + a, m * sizeof(wchar_t));
    dst[m] = 0;
    return m;
}

int env_wb_init(EnvWStrBuf *b)
{
    b->cap = 256;
    b->len = 0;
    b->p = (wchar_t *)malloc(b->cap * sizeof(wchar_t));
    if (!b->p) { b->cap = 0; return 0; }
    b->p[0] = 0;
    return 1;
}

void env_wb_free(EnvWStrBuf *b)
{
    free(b->p);
    b->p = NULL;
    b->len = b->cap = 0;
}

static int env_wb_reserve(EnvWStrBuf *b, size_t need)
{
    if (need <= b->cap) return 1;
    size_t nc = b->cap ? b->cap : 256;
    while (nc < need) nc *= 2;
    wchar_t *np = (wchar_t *)realloc(b->p, nc * sizeof(wchar_t));
    if (!np) return 0;
    b->p = np;
    b->cap = nc;
    return 1;
}

static void env_wb_putc(EnvWStrBuf *b, wchar_t c)
{
    if (!env_wb_reserve(b, b->len + 2)) return;
    b->p[b->len++] = c;
    b->p[b->len] = 0;
}

void env_wb_append(EnvWStrBuf *b, const wchar_t *s)
{
    size_t n = wcslen(s);
    if (!env_wb_reserve(b, b->len + n + 1)) return;
    memcpy(b->p + b->len, s, (n + 1) * sizeof(wchar_t));
    b->len += n;
}

void env_wb_appendf(EnvWStrBuf *b, const wchar_t *fmt, ...)
{
    wchar_t tmp[1024];
    va_list ap;
    va_start(ap, fmt);
    vswprintf(tmp, 1024, fmt, ap);
    tmp[1023] = 0;
    va_end(ap);
    env_wb_append(b, tmp);
}

/* 写 CSV 字段：含逗号/引号/换行时加引号，内部引号翻倍 */
void env_wb_append_csv(EnvWStrBuf *b, const wchar_t *s)
{
    int need = 0;
    for (const wchar_t *q = s; *q; q++) {
        if (*q == L',' || *q == L'"' || *q == L'\n' || *q == L'\r') { need = 1; break; }
    }
    if (!need) { env_wb_append(b, s); return; }
    env_wb_putc(b, L'"');
    for (const wchar_t *q = s; *q; q++) {
        if (*q == L'"') { env_wb_putc(b, L'"'); env_wb_putc(b, L'"'); }
        else env_wb_putc(b, *q);
    }
    env_wb_putc(b, L'"');
}

int env_write_text_file(const wchar_t *path, const wchar_t *content,
                        wchar_t *err, size_t errcap)
{
    FILE *fp = _wfopen(path, L"wb");
    if (!fp) {
        env_set_err(err, errcap, L"无法写入文件（可能被其他程序占用，或没有写入权限）：\r\n%ls", path);
        return -1;
    }

    int n = WideCharToMultiByte(CP_UTF8, 0, content, -1, NULL, 0, NULL, NULL);
    if (n <= 0) {
        fclose(fp);
        env_set_err(err, errcap, L"文本编码转换失败。");
        return -1;
    }
    char *u = (char *)malloc((size_t)n);
    if (!u) {
        fclose(fp);
        env_set_err(err, errcap, L"内存不足。");
        return -1;
    }
    WideCharToMultiByte(CP_UTF8, 0, content, -1, u, n, NULL, NULL);

    const unsigned char bom[3] = { 0xEF, 0xBB, 0xBF };   /* UTF-8 BOM，Excel 打开中文不乱码 */
    int ok = 1;
    if (fwrite(bom, 1, 3, fp) != 3) ok = 0;
    if (ok && fwrite(u, 1, (size_t)(n - 1), fp) != (size_t)(n - 1)) ok = 0;
    free(u);
    if (fclose(fp) != 0) ok = 0;

    if (!ok) {
        env_set_err(err, errcap, L"写入文件时出错（磁盘已满或文件被占用）：\r\n%ls", path);
        return -1;
    }
    return 0;
}

void env_dataset_init(EnvDataset *ds)
{
    if (!ds) return;
    ds->data = NULL;
    ds->count = 0;
    ds->cap = 0;
}

void env_dataset_free(EnvDataset *ds)
{
    if (!ds) return;
    free(ds->data);
    ds->data = NULL;
    ds->count = 0;
    ds->cap = 0;
}

void env_issues_init(EnvIssues *is)
{
    if (!is) return;
    is->data = NULL;
    is->count = 0;
    is->cap = 0;
}

void env_issues_free(EnvIssues *is)
{
    if (!is) return;
    free(is->data);
    is->data = NULL;
    is->count = 0;
    is->cap = 0;
}

void env_add_issue(EnvIssues *is, const wchar_t *fmt, ...)
{
    if (!is) return;
    if (is->count == is->cap) {
        size_t nc = is->cap ? is->cap * 2 : 32;
        EnvIssue *nd = (EnvIssue *)realloc(is->data, nc * sizeof(EnvIssue));
        if (!nd) return;   /* 记录问题失败不影响主流程 */
        is->data = nd;
        is->cap = nc;
    }
    EnvIssue *it = &is->data[is->count++];
    va_list ap;
    va_start(ap, fmt);
    vswprintf(it->msg, 200, fmt, ap);
    it->msg[199] = 0;
    va_end(ap);
}

int env_ds_push(EnvDataset *ds, const wchar_t *st, const wchar_t *tm,
                const wchar_t *fc, double v, int line, const wchar_t *file)
{
    if (ds->count == ds->cap) {
        size_t nc = ds->cap ? ds->cap * 2 : 256;
        EnvRecord *nd = (EnvRecord *)realloc(ds->data, nc * sizeof(EnvRecord));
        if (!nd) return -1;
        ds->data = nd;
        ds->cap = nc;
    }
    EnvRecord *r = &ds->data[ds->count++];
    env_copy_w(r->station, ENV_MAX_STATION, st);
    env_copy_w(r->datetime, ENV_MAX_TIME, tm);
    env_copy_w(r->factor, ENV_MAX_FACTOR, fc);
    r->value = v;
    r->src_line = line;
    env_copy_w(r->src_file, ENV_MAX_PATH, file);
    return 0;
}

/* 录入 / 修改共用的校验：去掉首尾空白并按内部长度截断，逐项检查 */
static int env_check_fields(const wchar_t *station, const wchar_t *datetime,
                            const wchar_t *factor, double value,
                            wchar_t *err, size_t errcap)
{
    wchar_t st[ENV_MAX_STATION], tm[ENV_MAX_TIME], fc[ENV_MAX_FACTOR];
    env_trim_to(st, ENV_MAX_STATION, station);
    env_trim_to(tm, ENV_MAX_TIME, datetime);
    env_trim_to(fc, ENV_MAX_FACTOR, factor);

    if (!st[0]) { env_set_err(err, errcap, L"站点不能为空。"); return -1; }
    if (!tm[0]) { env_set_err(err, errcap, L"监测时间不能为空，例如 2026-03-01 08:00。"); return -1; }
    if (!fc[0]) { env_set_err(err, errcap, L"监测因子不能为空，例如 PM2.5。"); return -1; }
    if (!(value >= 0.0) || value != value || value > 1e9) {
        env_set_err(err, errcap, L"数值必须是 0 ~ 1000000000 之间的数字。");
        return -1;
    }
    return 0;
}

int env_add_record(EnvDataset *ds, const wchar_t *station, const wchar_t *datetime,
                   const wchar_t *factor, double value, wchar_t *err, size_t errcap)
{
    if (err && errcap) err[0] = 0;
    if (!ds) return -1;
    if (env_check_fields(station, datetime, factor, value, err, errcap) != 0) return -1;

    wchar_t st[ENV_MAX_STATION], tm[ENV_MAX_TIME], fc[ENV_MAX_FACTOR];
    env_trim_to(st, ENV_MAX_STATION, station);
    env_trim_to(tm, ENV_MAX_TIME, datetime);
    env_trim_to(fc, ENV_MAX_FACTOR, factor);
    if (env_ds_push(ds, st, tm, fc, value, 0, L"") != 0) {
        env_set_err(err, errcap, L"内存不足，无法添加记录。");
        return -1;
    }
    return 0;
}

int env_update_record(EnvDataset *ds, size_t index, const wchar_t *station, const wchar_t *datetime,
                      const wchar_t *factor, double value, wchar_t *err, size_t errcap)
{
    if (err && errcap) err[0] = 0;
    if (!ds || index >= ds->count) {
        env_set_err(err, errcap, L"要修改的记录不存在（可能已被删除）。");
        return -1;
    }
    if (env_check_fields(station, datetime, factor, value, err, errcap) != 0) return -1;

    wchar_t st[ENV_MAX_STATION], tm[ENV_MAX_TIME], fc[ENV_MAX_FACTOR];
    env_trim_to(st, ENV_MAX_STATION, station);
    env_trim_to(tm, ENV_MAX_TIME, datetime);
    env_trim_to(fc, ENV_MAX_FACTOR, factor);

    EnvRecord *r = &ds->data[index];
    env_copy_w(r->station, ENV_MAX_STATION, st);
    env_copy_w(r->datetime, ENV_MAX_TIME, tm);
    env_copy_w(r->factor, ENV_MAX_FACTOR, fc);
    r->value = value;
    /* src_file / src_line 不动：修改后仍能追到原始来源 */
    return 0;
}

int env_delete_record(EnvDataset *ds, size_t index)
{
    if (!ds || index >= ds->count) return -1;
    if (index + 1 < ds->count) {
        memmove(&ds->data[index], &ds->data[index + 1],
                (ds->count - index - 1) * sizeof(EnvRecord));
    }
    ds->count--;
    return 0;
}

int env_parse_number(const wchar_t *s, double *out)
{
    if (!s || !out) return 0;
    while (*s && env_is_ws(*s)) s++;
    if (!*s) return 0;

    wchar_t *end = NULL;
    errno = 0;
    double v = wcstod(s, &end);
    if (end == s) return 0;
    while (*end && env_is_ws(*end)) end++;
    if (*end) return 0;                    /* 尾部有多余字符，如 "68.5mg" "abc" */
    if (errno == ERANGE) return 0;         /* 上溢/下溢 */
    if (isnan(v) || isinf(v)) return 0;    /* "nan" "inf" */
    if (v < 0.0 || v > 1e9) return 0;      /* 环境监测值不可能是负数或十亿以上 */
    *out = v;
    return 1;
}

/*
 * 限值表：GB 3095-2026《环境空气质量标准》二级标准。
 * 当前处于过渡阶段（2026-03-01 至 2030-12-31），采用过渡阶段浓度限值：
 *   PM2.5 60、PM10 120、SO2 150、NO2 80、NOx 100、TSP 300（均为日平均，μg/m³）；
 *   O3 160（日最大 8 小时滑动平均，μg/m³）；CO 4（日平均，mg/m³）。
 * 判定规则：单条记录的数值 > 限值 即计 1 次超标（课程设计简化口径，报表里会写明）。
 * 不在表内的因子（如 CO2、泛指的 VOCs）没有环境空气质量国标限值，不判定超标。
 * 同时收录常见中文名，避免“臭氧”“二氧化硫”等写法被误判为无标准。
 */
double env_limit_of(const wchar_t *factor)
{
    static const struct { const wchar_t *name; double limit; } tab[] = {
        { L"PM2.5",       60.0 },
        { L"细颗粒物",    60.0 },
        { L"PM10",        120.0 },
        { L"可吸入颗粒物", 120.0 },
        { L"SO2",         150.0 },
        { L"二氧化硫",    150.0 },
        { L"NO2",         80.0 },
        { L"二氧化氮",    80.0 },
        { L"NOx",         100.0 },
        { L"氮氧化物",    100.0 },
        { L"TSP",         300.0 },
        { L"总悬浮颗粒物", 300.0 },
        { L"O3",          160.0 },
        { L"臭氧",        160.0 },
        { L"CO",          4.0 },
        { L"一氧化碳",    4.0 },
    };
    if (!factor) return -1.0;
    for (size_t i = 0; i < sizeof(tab) / sizeof(tab[0]); i++) {
        if (_wcsicmp(factor, tab[i].name) == 0) return tab[i].limit;
    }
    return -1.0;
}
