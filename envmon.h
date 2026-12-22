/*
 * envmon.h —— C3 环境监测数据记录与统计分析（核心逻辑接口）
 *
 * 模块划分：
 *   核心逻辑  data.c（数据与工具）/ csv_import.c（导入）/ analysis.c（统计与导出）
 *   界面层    main.c（Win32 图形界面：按钮栏、手动录入、报表列表、运行日志）
 * 本头文件只暴露核心逻辑给界面层使用的公共接口；模块间共享声明见 core_internal.h。
 *
 * 所有字符串统一使用 UTF-16（wchar_t），保证中文列名/站点名在任意系统代码页下都不乱码。
 */
#ifndef ENVMON_H
#define ENVMON_H

#include <stddef.h>
#include <wchar.h>

#define ENV_MAX_STATION 32
#define ENV_MAX_TIME    32
#define ENV_MAX_FACTOR  24
#define ENV_MAX_PATH    260

/* 一条有效的监测记录 */
typedef struct {
    wchar_t station[ENV_MAX_STATION];   /* 站点 */
    wchar_t datetime[ENV_MAX_TIME];     /* 监测时间（原样保留字符串） */
    wchar_t factor[ENV_MAX_FACTOR];     /* 监测因子，如 PM2.5 */
    double  value;                      /* 监测数值 */
    int     src_line;                   /* 来源行号（1 起，0 表示手动录入） */
    wchar_t src_file[ENV_MAX_PATH];     /* 来源文件名 */
} EnvRecord;

typedef struct {
    EnvRecord *data;
    size_t count;
    size_t cap;
} EnvDataset;

/* 导入过程中发现的问题（少列、空值、非法数值……），只提示不中断 */
typedef struct {
    wchar_t msg[200];       /* 已包含文件名和行号的完整提示 */
} EnvIssue;

typedef struct {
    EnvIssue *data;
    size_t count;
    size_t cap;
} EnvIssues;

/* 按（站点 + 因子）分组后的统计结果 */
typedef struct {
    wchar_t station[ENV_MAX_STATION];
    wchar_t factor[ENV_MAX_FACTOR];
    size_t  n;          /* 样本数 */
    double  mean;       /* 均值 */
    double  max;        /* 峰值 */
    double  min;        /* 最小值 */
    size_t  exceed;     /* 超标次数 */
    double  limit;      /* 标准限值；< 0 表示该因子无标准，不判定超标 */
} EnvStat;

void env_dataset_init(EnvDataset *ds);
void env_dataset_free(EnvDataset *ds);
void env_issues_init(EnvIssues *is);
void env_issues_free(EnvIssues *is);

/*
 * 导入一个 CSV 文件。
 * 返回 0：文件被接受（可能有部分问题行被跳过，详情看 issues）；
 * 返回 -1：文件级错误（打不开、空文件、缺少必需列、第 1 行不是表头……），err 里是给用户看的说明。
 * 关键点：任何错误都通过返回值 + err 报告，绝不崩溃、绝不越界。
 */
int env_load_csv(const wchar_t *path, EnvDataset *ds, EnvIssues *issues,
                 wchar_t *err, size_t errcap);

/* 手动录入一条记录：返回 0 成功，-1 失败（err 说明原因） */
int env_add_record(EnvDataset *ds, const wchar_t *station, const wchar_t *datetime,
                   const wchar_t *factor, double value, wchar_t *err, size_t errcap);

/* 修改第 index 条记录（从 0 开始），来源文件与行号保持不变。
 * 校验规则与 env_add_record 相同；返回 0 成功，-1 失败（err 说明原因） */
int env_update_record(EnvDataset *ds, size_t index, const wchar_t *station, const wchar_t *datetime,
                      const wchar_t *factor, double value, wchar_t *err, size_t errcap);

/* 删除第 index 条记录（从 0 开始），后面的记录依次前移。返回 0 成功，-1 下标无效 */
int env_delete_record(EnvDataset *ds, size_t index);

/* 把文本解析为非负有限数值：返回 1 成功，0 失败（空、非数字、nan/inf、负数、过大） */
int env_parse_number(const wchar_t *s, double *out);

/* 查询因子的国标限值；未知因子返回 -1 */
double env_limit_of(const wchar_t *factor);

/* 计算统计结果，按 站点→因子 排序；返回分组数，*out 由调用者用 env_free_stats 释放 */
size_t env_compute_stats(const EnvDataset *ds, EnvStat **out);
void   env_free_stats(EnvStat *stats);

/* 导出统计报表 CSV（UTF-8 带 BOM，Excel 可直接打开）。返回 0 成功，-1 失败 */
int env_export_report_csv(const wchar_t *path, const EnvStat *stats, size_t n,
                          wchar_t *err, size_t errcap);

/* 导出超标明细 CSV（每条超标记录一行）。返回 0 成功，-1 失败 */
int env_export_exceed_csv(const wchar_t *path, const EnvDataset *ds,
                          wchar_t *err, size_t errcap);

#endif /* ENVMON_H */
