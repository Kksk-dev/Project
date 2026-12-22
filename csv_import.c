/*
 * csv_import.c —— 文本读取/编码识别、CSV 解析与表头校验
 */
#include "core_internal.h"
#include <windows.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

#define ENV_MAX_READ (64u * 1024u * 1024u)   /* 单个文件上限 64 MB */

unsigned char *env_read_all(const wchar_t *path, size_t *out_len)
{
    FILE *fp = _wfopen(path, L"rb");
    if (!fp) return NULL;

    size_t cap = 16384, len = 0;
    unsigned char *b = (unsigned char *)malloc(cap);
    if (!b) { fclose(fp); return NULL; }

    for (;;) {
        if (len == cap) {
            if (cap >= ENV_MAX_READ) { free(b); fclose(fp); return NULL; }
            cap *= 2;
            unsigned char *nb = (unsigned char *)realloc(b, cap);
            if (!nb) { free(b); fclose(fp); return NULL; }
            b = nb;
        }
        size_t r = fread(b + len, 1, cap - len, fp);
        len += r;
        if (r == 0) break;
    }
    fclose(fp);
    *out_len = len;
    return b;
}

static int is_valid_utf8(const unsigned char *s, size_t n)
{
    size_t i = 0;
    while (i < n) {
        unsigned char c = s[i];
        if (c < 0x80) { i++; continue; }
        int need;
        unsigned int cp;
        if ((c & 0xE0) == 0xC0) { need = 1; cp = c & 0x1Fu; }
        else if ((c & 0xF0) == 0xE0) { need = 2; cp = c & 0x0Fu; }
        else if ((c & 0xF8) == 0xF0) { need = 3; cp = c & 0x07u; }
        else return 0;
        if (i + (size_t)need >= n) return 0;
        for (int k = 1; k <= need; k++) {
            if ((s[i + (size_t)k] & 0xC0) != 0x80) return 0;
            cp = (cp << 6) | (s[i + (size_t)k] & 0x3Fu);
        }
        if (need == 1 && cp < 0x80u) return 0;
        if (need == 2 && cp < 0x800u) return 0;
        if (need == 3 && cp < 0x10000u) return 0;
        if (cp > 0x10FFFFu || (cp >= 0xD800u && cp <= 0xDFFFu)) return 0;
        i += (size_t)need + 1;
    }
    return 1;
}

wchar_t *env_decode_bytes(const unsigned char *buf, size_t len, size_t *out_len)
{
    if (out_len) *out_len = 0;
    if (!buf) return NULL;

    /* UTF-16 LE（BOM FF FE） */
    if (len >= 2 && buf[0] == 0xFF && buf[1] == 0xFE) {
        size_t n = (len - 2) / 2;
        wchar_t *w = (wchar_t *)malloc((n + 1) * sizeof(wchar_t));
        if (!w) return NULL;
        memcpy(w, buf + 2, n * sizeof(wchar_t));
        w[n] = 0;
        if (out_len) *out_len = n;
        return w;
    }
    size_t off = 0;
    if (len >= 3 && buf[0] == 0xEF && buf[1] == 0xBB && buf[2] == 0xBF) off = 3;

    UINT cp = is_valid_utf8(buf + off, len - off) ? CP_UTF8 : 936u; /* 936 = GBK */
    const char *src = (const char *)(buf + off);
    int srclen = (int)(len - off);

    int n = MultiByteToWideChar(cp, 0, src, srclen, NULL, 0);
    if (n <= 0 && cp == CP_UTF8) {
        cp = 936u;
        n = MultiByteToWideChar(cp, 0, src, srclen, NULL, 0);
    }
    if (n <= 0) return NULL;

    wchar_t *w = (wchar_t *)malloc(((size_t)n + 1) * sizeof(wchar_t));
    if (!w) return NULL;
    MultiByteToWideChar(cp, 0, src, srclen, w, n);
    w[n] = 0;
    if (out_len) *out_len = (size_t)n;
    return w;
}

#define ENV_MAX_FIELDS 64

typedef struct { const wchar_t *p; size_t len; } Field;

/* 按逗号切分一行，支持双引号包裹（"a,b"）和引号转义（""） */
static int split_line(const wchar_t *s, size_t len, Field *out, int maxf)
{
    int n = 0;
    size_t i = 0;
    for (;;) {
        if (n >= maxf) return n;
        size_t start, flen;
        if (i < len && s[i] == L'"') {
            i++;
            start = i;
            while (i < len && !(s[i] == L'"' && !(i + 1 < len && s[i + 1] == L'"'))) {
                if (s[i] == L'"') i += 2;
                else i++;
            }
            flen = i - start;
            if (i < len) i++;                               /* 跳过结束引号 */
            while (i < len && s[i] != L',') i++;            /* 引号后的多余字符忽略 */
        } else {
            start = i;
            while (i < len && s[i] != L',') i++;
            flen = i - start;
        }
        out[n].p = s + start;
        out[n].len = flen;
        n++;
        if (i < len && s[i] == L',') {
            i++;
            if (i >= len) {                                 /* 行尾逗号 → 最后一个空字段 */
                if (n < maxf) { out[n].p = s + i; out[n].len = 0; n++; }
                return n;
            }
            continue;
        }
        return n;
    }
}

/* 字段 → 以 0 结尾的字符串：还原 "" 转义、去首尾空白，返回处理后长度 */
static size_t field_copy(wchar_t *dst, size_t cap, Field f)
{
    if (cap == 0) return 0;
    wchar_t tmp[512];
    size_t n = 0;
    for (size_t i = 0; i < f.len && n + 1 < 512; i++) {
        if (f.p[i] == L'"' && i + 1 < f.len && f.p[i + 1] == L'"') { tmp[n++] = L'"'; i++; }
        else tmp[n++] = f.p[i];
    }
    tmp[n] = 0;
    size_t a = 0, b = n;
    while (a < b && env_is_ws(tmp[a])) a++;
    while (b > a && env_is_ws(tmp[b - 1])) b--;
    size_t m = b - a;
    if (m >= cap) m = cap - 1;
    memcpy(dst, tmp + a, m * sizeof(wchar_t));
    dst[m] = 0;
    return m;
}

enum { R_STATION = 0, R_TIME, R_FACTOR, R_VALUE, R_COUNT };

static const wchar_t *const kAlias[R_COUNT][8] = {
    /* 站点 */ { L"站点", L"监测点", L"测点", L"点位", L"站名", L"station", L"site", NULL },
    /* 时间 */ { L"时间", L"日期", L"监测时间", L"采样时间", L"datetime", L"time", L"date", NULL },
    /* 因子 */ { L"因子", L"监测因子", L"监测项目", L"项目", L"指标", L"factor", L"param", L"parameter" },
    /* 数值 */ { L"数值", L"浓度", L"监测值", L"测量值", L"监测结果", L"value", L"concentration", L"result" },
};

static const wchar_t *const kRoleName[R_COUNT] = { L"站点", L"时间", L"因子", L"数值" };

static int match_role(int role, const wchar_t *name)
{
    for (int k = 0; k < 8 && kAlias[role][k]; k++) {
        if (_wcsicmp(kAlias[role][k], name) == 0) return 1;
    }
    return 0;
}

int env_load_csv(const wchar_t *path, EnvDataset *ds, EnvIssues *issues,
                 wchar_t *err, size_t errcap)
{
    if (!path || !ds) return -1;
    if (err && errcap) err[0] = 0;

    size_t blen = 0;
    unsigned char *bytes = env_read_all(path, &blen);
    if (!bytes) {
        env_set_err(err, errcap, L"无法打开文件（路径不存在、没有权限，或文件超过 64MB）：\r\n%ls", path);
        return -1;
    }
    if (blen == 0) {
        free(bytes);
        env_set_err(err, errcap, L"文件是空的（0 字节）：\r\n%ls", path);
        return -1;
    }

    size_t wlen = 0;
    wchar_t *text = env_decode_bytes(bytes, blen, &wlen);
    free(bytes);
    if (!text || wlen == 0) {
        free(text);
        env_set_err(err, errcap, L"文件里没有可读内容（编码无法识别或只有 BOM）：\r\n%ls", path);
        return -1;
    }

    const wchar_t *fname = path;
    for (const wchar_t *q = path; *q; q++) {
        if (*q == L'\\' || *q == L'/') fname = q + 1;
    }

    int col[R_COUNT] = { -1, -1, -1, -1 };
    int header_cols = 0;
    int have_header = 0;
    int lineno = 0;
    size_t pos = 0;

    while (pos < wlen) {
        size_t start = pos;
        while (pos < wlen && text[pos] != L'\n' && text[pos] != L'\r') pos++;
        size_t llen = pos - start;
        if (pos < wlen) {
            if (text[pos] == L'\r') pos++;
            if (pos < wlen && text[pos] == L'\n') pos++;
        }
        lineno++;
        const wchar_t *line = text + start;

        int blank = 1;
        for (size_t k = 0; k < llen; k++) {
            if (!env_is_ws(line[k])) { blank = 0; break; }
        }
        if (blank) continue;

        Field f[ENV_MAX_FIELDS];
        int nf = split_line(line, llen, f, ENV_MAX_FIELDS);

        /* ---------- 第一行非空行 = 表头 ---------- */
        if (!have_header) {
            header_cols = nf;
            int matched = 0;
            wchar_t hdesc[512];
            hdesc[0] = 0;

            for (int k = 0; k < nf; k++) {
                wchar_t nm[128];
                field_copy(nm, 128, f[k]);
                if (k > 0) env_str_append(hdesc, 512, L",");
                env_str_append(hdesc, 512, nm[0] ? nm : L"(空)");
                if (!nm[0]) continue;
                for (int r = 0; r < R_COUNT; r++) {
                    if (col[r] < 0 && match_role(r, nm)) { col[r] = k; matched++; break; }
                }
            }

            if (matched == 0) {
                env_set_err(err, errcap,
                        L"第 1 行不是可识别的表头，没有找到任何列名。\r\n文件：%ls\r\n第 1 行内容：%ls\r\n"
                        L"请确认第一行是表头，并且包含列：站点、时间、因子、数值。",
                        fname, hdesc);
                free(text);
                return -1;
            }

            wchar_t miss[128];
            miss[0] = 0;
            int nmiss = 0;
            for (int r = 0; r < R_COUNT; r++) {
                if (col[r] < 0) {
                    if (nmiss++) env_str_append(miss, 128, L"、");
                    env_str_append(miss, 128, kRoleName[r]);
                }
            }
            if (nmiss > 0) {
                env_set_err(err, errcap,
                        L"CSV 缺少必需列：【%ls】。\r\n文件：%ls\r\n第 1 行表头（共 %d 列）：%ls\r\n"
                        L"本程序需要 4 个必需列：站点、时间、因子、数值（列顺序不限，多余列会被忽略）。",
                        miss, fname, nf, hdesc);
                free(text);
                return -1;
            }

            have_header = 1;
            continue;
        }

        /* ---------- 数据行 ---------- */
        if (nf < header_cols) {
            env_add_issue(issues, L"%ls 第 %d 行只有 %d 列（表头共 %d 列），字段不足，已跳过该行。",
                          fname, lineno, nf, header_cols);
            continue;
        }
        if (nf > header_cols) {
            env_add_issue(issues, L"%ls 第 %d 行有 %d 列（表头共 %d 列），多余字段已忽略。",
                          fname, lineno, nf, header_cols);
        }

        wchar_t st[ENV_MAX_STATION], tm[ENV_MAX_TIME], fc[ENV_MAX_FACTOR], vs[128];
        field_copy(st, ENV_MAX_STATION, f[col[R_STATION]]);
        field_copy(tm, ENV_MAX_TIME, f[col[R_TIME]]);
        field_copy(fc, ENV_MAX_FACTOR, f[col[R_FACTOR]]);
        field_copy(vs, 128, f[col[R_VALUE]]);

        if (!st[0] || !tm[0] || !fc[0]) {
            env_add_issue(issues, L"%ls 第 %d 行“站点/时间/因子”存在空值，已跳过该行。", fname, lineno);
            continue;
        }
        if (!vs[0]) {
            env_add_issue(issues, L"%ls 第 %d 行“数值”为空，已跳过该行。", fname, lineno);
            continue;
        }
        double v = 0.0;
        if (!env_parse_number(vs, &v)) {
            if (vs[0] == L'-') {
                env_add_issue(issues, L"%ls 第 %d 行数值“%ls”为负数，已跳过该行。", fname, lineno, vs);
            } else {
                env_add_issue(issues, L"%ls 第 %d 行数值“%ls”不是有效数字，已跳过该行。", fname, lineno, vs);
            }
            continue;
        }
        if (env_ds_push(ds, st, tm, fc, v, lineno, fname) != 0) {
            env_set_err(err, errcap, L"内存不足，导入中止：%ls", fname);
            free(text);
            return -1;
        }
    }

    free(text);
    if (!have_header) {
        env_set_err(err, errcap, L"文件里只有空行，找不到表头：%ls", fname);
        return -1;
    }
    return 0;
}
