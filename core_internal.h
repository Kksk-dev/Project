/*
 * core_internal.h —— 核心模块内部共享声明
 *
 * 仅供 data.c / csv_import.c / analysis.c / main.c 之间协作使用；
 * 对外公开的业务接口仍然集中在 envmon.h。
 */
#ifndef ENV_CORE_INTERNAL_H
#define ENV_CORE_INTERNAL_H

#include "envmon.h"
#include <stddef.h>
#include <wchar.h>

/* ---------- 公共宽字符工具（data.c） ---------- */
typedef struct {
    wchar_t *p;
    size_t len, cap;
} EnvWStrBuf;

void env_set_err(wchar_t *err, size_t cap, const wchar_t *fmt, ...);
void env_copy_w(wchar_t *dst, size_t cap, const wchar_t *src);
void env_str_append(wchar_t *dst, size_t cap, const wchar_t *s);
int  env_is_ws(wchar_t c);
void env_fmt_num(double v, wchar_t *out, size_t cap);
size_t env_trim_to(wchar_t *dst, size_t cap, const wchar_t *src);

int  env_wb_init(EnvWStrBuf *b);
void env_wb_free(EnvWStrBuf *b);
void env_wb_append(EnvWStrBuf *b, const wchar_t *s);
void env_wb_appendf(EnvWStrBuf *b, const wchar_t *fmt, ...);
void env_wb_append_csv(EnvWStrBuf *b, const wchar_t *s);
int  env_write_text_file(const wchar_t *path, const wchar_t *content,
                         wchar_t *err, size_t errcap);

/* ---------- 数据集写入（data.c） ---------- */
int  env_ds_push(EnvDataset *ds, const wchar_t *st, const wchar_t *tm,
                 const wchar_t *fc, double v, int line, const wchar_t *file);
void env_add_issue(EnvIssues *is, const wchar_t *fmt, ...);

/* ---------- 文本读取与解码（csv_import.c） ---------- */
unsigned char *env_read_all(const wchar_t *path, size_t *out_len);
wchar_t *env_decode_bytes(const unsigned char *buf, size_t len, size_t *out_len);

/* ---------- 时间规整（analysis.c） ----------
 * 把 2026-3-1 8:05 / 2026年3月1日 8时5分 等写法补零成 2026-03-01 08:05；
 * 认不出来就原样拷贝并返回 0。界面层画趋势图时也用它给时间排序。 */
int env_normalize_time(const wchar_t *in, wchar_t *out, size_t cap);

#endif /* ENV_CORE_INTERNAL_H */
