/*
 * analysis.c —— 分组统计、时间规整与报表导出
 */
#include "envmon.h"
#include "core_internal.h"
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

static int cmp_stat(const void *a, const void *b)
{
    const EnvStat *x = (const EnvStat *)a;
    const EnvStat *y = (const EnvStat *)b;
    int c = wcscmp(x->station, y->station);
    if (c != 0) return c;
    return wcscmp(x->factor, y->factor);
}

size_t env_compute_stats(const EnvDataset *ds, EnvStat **out)
{
    if (out) *out = NULL;
    if (!ds || ds->count == 0 || !out) return 0;

    size_t cap = 16, n = 0;
    EnvStat *st = (EnvStat *)malloc(cap * sizeof(EnvStat));
    if (!st) return 0;

    for (size_t i = 0; i < ds->count; i++) {
        const EnvRecord *r = &ds->data[i];

        size_t g = n;
        for (size_t k = 0; k < n; k++) {
            if (wcscmp(st[k].station, r->station) == 0 && wcscmp(st[k].factor, r->factor) == 0) {
                g = k;
                break;
            }
        }
        if (g == n) {
            if (n == cap) {
                cap *= 2;
                EnvStat *ns = (EnvStat *)realloc(st, cap * sizeof(EnvStat));
                if (!ns) { free(st); return 0; }
                st = ns;
            }
            memset(&st[n], 0, sizeof(EnvStat));
            env_copy_w(st[n].station, ENV_MAX_STATION, r->station);
            env_copy_w(st[n].factor, ENV_MAX_FACTOR, r->factor);
            st[n].limit = env_limit_of(r->factor);
            st[n].min = r->value;
            st[n].max = r->value;
            n++;
        }

        EnvStat *s = &st[g];
        s->n++;
        s->mean += r->value;                       /* 先累加，最后再除 */
        if (r->value > s->max) s->max = r->value;
        if (r->value < s->min) s->min = r->value;
        if (s->limit >= 0.0 && r->value > s->limit) s->exceed++;
    }

    for (size_t k = 0; k < n; k++) {
        if (st[k].n > 0) st[k].mean /= (double)st[k].n;
    }
    qsort(st, n, sizeof(EnvStat), cmp_stat);

    *out = st;
    return n;
}

void env_free_stats(EnvStat *stats)
{
    free(stats);
}

static int parse_uint(const wchar_t **pp, int *out, int maxd)
{
    const wchar_t *p = *pp;
    int v = 0, n = 0;
    while (*p >= L'0' && *p <= L'9' && n < maxd) {
        v = v * 10 + (int)(*p - L'0');
        p++;
        n++;
    }
    if (n == 0) return 0;
    *pp = p;
    *out = v;
    return n;
}

static int is_date_sep(wchar_t c)
{
    return c == L'-' || c == L'/' || c == L'.' || c == L'年' || c == L'月';
}

/*
 * 把 2006-3-21 6:51 / 2006/3/21 6:51 / 2006年3月21日 6时51分 / 2006-03-21T06:51:30
 * 统一补零成 2006-03-21 06:51（有秒则带秒；只有日期则只输出日期）。
 * 认不出来就原样拷贝，返回 0。
 */
int env_normalize_time(const wchar_t *in, wchar_t *out, size_t cap)
{
    if (!out || cap == 0) return 0;
    wchar_t s[64];
    env_trim_to(s, 64, in ? in : L"");

    const wchar_t *p = s;
    int y = 0, mo = 0, d = 0, H = 0, Mi = 0, S = 0;
    int has_time = 0, has_sec = 0, ok = 0;

    do {
        if (!parse_uint(&p, &y, 4) || y < 1900 || y > 2999) break;
        if (!is_date_sep(*p)) break;
        p++;
        if (!parse_uint(&p, &mo, 2) || mo < 1 || mo > 12) break;
        if (!is_date_sep(*p)) break;
        p++;
        if (!parse_uint(&p, &d, 2) || d < 1 || d > 31) break;
        if (*p == L'日') p++;
        while (*p == L' ') p++;
        if (*p == L'T' || *p == L't') p++;

        if (*p >= L'0' && *p <= L'9') {
            has_time = 1;
            if (!parse_uint(&p, &H, 2) || H > 23) break;
            if (*p == L':' || *p == L'：' || *p == L'时') {
                p++;
                if (!parse_uint(&p, &Mi, 2) || Mi > 59) break;
                if (*p == L'分') p++;
                if (*p == L':' || *p == L'：') {
                    p++;
                    if (!parse_uint(&p, &S, 2) || S > 59) break;
                    has_sec = 1;
                    if (*p == L'秒') p++;
                }
            }
        }
        while (*p == L' ') p++;
        if (*p != 0) break;
        ok = 1;
    } while (0);

    if (!ok) {
        env_copy_w(out, cap, s);
        return 0;
    }
    if (has_time) {
        if (has_sec) swprintf(out, cap, L"%04d-%02d-%02d %02d:%02d:%02d", y, mo, d, H, Mi, S);
        else         swprintf(out, cap, L"%04d-%02d-%02d %02d:%02d", y, mo, d, H, Mi);
    } else {
        swprintf(out, cap, L"%04d-%02d-%02d", y, mo, d);
    }
    out[cap - 1] = 0;
    return 1;
}

int env_export_report_csv(const wchar_t *path, const EnvStat *stats, size_t n,
                          wchar_t *err, size_t errcap)
{
    if (err && errcap) err[0] = 0;
    EnvWStrBuf b;
    if (!env_wb_init(&b)) { env_set_err(err, errcap, L"内存不足。"); return -1; }

    env_wb_append(&b, L"站点,监测因子,样本数,均值,峰值,最小值,限值,超标次数,超标率(%),状态\r\n");
    for (size_t i = 0; i < n; i++) {
        const EnvStat *s = &stats[i];
        wchar_t a[48], mx[48], mn[48], lim[48];
        env_fmt_num(s->mean, a, 48);
        env_fmt_num(s->max, mx, 48);
        env_fmt_num(s->min, mn, 48);

        env_wb_append_csv(&b, s->station);
        env_wb_append(&b, L",");
        env_wb_append_csv(&b, s->factor);
        env_wb_appendf(&b, L",%u,%ls,%ls,%ls,", (unsigned)s->n, a, mx, mn);

        if (s->limit >= 0.0) {
            env_fmt_num(s->limit, lim, 48);
            double rate = 100.0 * (double)s->exceed / (double)s->n;
            env_wb_appendf(&b, L"%ls,%u,%.1f%%,%ls\r\n", lim, (unsigned)s->exceed, rate,
                           s->exceed > 0 ? L"超标" : L"达标");
        } else {
            env_wb_append(&b, L",,,无标准\r\n");
        }
    }

    int rc = env_write_text_file(path, b.p, err, errcap);
    env_wb_free(&b);
    return rc;
}

int env_export_exceed_csv(const wchar_t *path, const EnvDataset *ds,
                          wchar_t *err, size_t errcap)
{
    if (err && errcap) err[0] = 0;
    EnvWStrBuf b;
    if (!env_wb_init(&b)) { env_set_err(err, errcap, L"内存不足。"); return -1; }

    env_wb_append(&b, L"站点,时间,监测因子,数值,限值,来源文件,来源行号\r\n");
    for (size_t i = 0; ds && i < ds->count; i++) {
        const EnvRecord *r = &ds->data[i];
        double lim = env_limit_of(r->factor);
        if (lim < 0.0 || r->value <= lim) continue;

        wchar_t a[48], c[48], tm[64], tcell[96];
        env_fmt_num(r->value, a, 48);
        env_fmt_num(lim, c, 48);
        env_normalize_time(r->datetime, tm, 64);
        /* 时间写成 ="2006-03-21 06:51" 这种形式：Excel 会按文本显示，
         * 不会把时间认成日期（认成日期后列窄时就会显示成 ######）。 */
        swprintf(tcell, 96, L"=\"%ls\"", tm);
        tcell[95] = 0;

        env_wb_append_csv(&b, r->station);
        env_wb_append(&b, L",");
        env_wb_append_csv(&b, tcell);
        env_wb_append(&b, L",");
        env_wb_append_csv(&b, r->factor);
        env_wb_appendf(&b, L",%ls,%ls,", a, c);
        if (r->src_file[0]) {
            env_wb_append_csv(&b, r->src_file);
            env_wb_appendf(&b, L",%d\r\n", r->src_line);
        } else {
            env_wb_append(&b, L"手动录入,\r\n");     /* 手动录入的记录没有来源文件/行号 */
        }
    }

    int rc = env_write_text_file(path, b.p, err, errcap);
    env_wb_free(&b);
    return rc;
}
