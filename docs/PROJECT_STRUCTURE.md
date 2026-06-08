# 项目结构说明

这份文件用于区分入口脚本、核心模块、KPI 清洗模块和本地生成物，避免后续继续堆叠重复脚本。

## 推荐入口

- `run_kpi_combined.py`：推荐的组合 KPI 入口，一个 Excel 输出所有 KPI sheet。当前是新增文件，确认稳定后可以作为日常主入口。
- `run_delivery_pick_kpi_batch.py`????? KPI ???????????? KPI ?????????????????????
- `run_kpi_pipeline.py`：批量流水线入口，导出原始 Excel 后分别生成多个 KPI 文件。
- `run_delivery_kpi_once.py`：旧的出库 KPI 单次入口，只覆盖出库波次 KPI，适合兼容旧用法。

## 核心模块

- `kpi_common.py`：KPI/Excel 公共工具函数，包括日期解析、表头查找、KPI 时间窗口、列宽和基础表头样式。
- `omp_api.py`：OMP API 访问层，包括创建 session、导出任务、下载任务、按波次解析拣货人。
- `omp_auth.py`：登录并生成/更新 storage state。
- `silent_auth.py`：从 storage state 或 token 创建请求 session 的轻量认证工具。
- `track_key.py`：生成 OMP 请求需要的 Track-Key。

## KPI 清洗模块

- `clean_delivery_kpi.py`：出库波次 KPI，保留出库单主 sheet，生成拣货时间窗口和波次汇总 sheet。
- `clean_picker_performance_kpi.py`：拣货人绩效 KPI。
- `clean_delivery_leadtime_kpi.py`：出库时效 KPI。
- `clean_receiving_kpi.py`：入库 KPI。

## 导出工具

- `export_delivery_once.py`：出库单专用导出工具，当前仍被入口脚本复用。
- `export_omp_generic.py`：通用导出工具。`delivery` 模板可用；`receiving` 和 `inventory` 模板仍是占位配置，不能直接当作稳定入口。

## 本地生成物

这些文件不应该进入 Git，当前 `.gitignore` 已覆盖：

- `output/`：导出的业务 Excel 和 KPI 结果。
- `__pycache__/`、`scheduler_app/__pycache__/`：Python 编译缓存。
- `storage_state.json`：浏览器登录态，包含敏感认证信息。
- `*.xlsx`、`*.csv`、`*.log`、`*.har`：业务数据或运行日志。

## 疑似废弃或待确认

- `scheduler_app/` 当前只剩 `__pycache__`，没有源代码。确认不再使用后可以删除整个目录。
- `run_delivery_kpi_once.py` 与 `run_kpi_pipeline.py`、`run_kpi_combined.py` 有入口重叠。建议保留到组合入口稳定后再归档。
- `export_delivery_once.py` 与 `export_omp_generic.py` 有导出能力重叠。但通用导出模板尚未完全配置，所以暂时不要删除专用导出脚本。

## 整理原则

1. 新的 Excel/KPI 通用逻辑优先放入 `kpi_common.py`。
2. 新的 OMP 请求逻辑优先放入 `omp_api.py`。
3. 入口脚本只编排流程，不复制 API 请求或 Excel 基础工具函数。
4. 本地业务数据、登录态和缓存只保留在工作目录，不提交到 Git。
