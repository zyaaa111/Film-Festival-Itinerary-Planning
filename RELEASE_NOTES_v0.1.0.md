# v0.1.0 - 首个公开版本

这是 Film Festival Itinerary Planning 的首个公开版本。

## 适用范围与兼容性声明

本项目目前基于 `2025 年上海国际电影节官方排片表` 制作和验证。

请注意：

- 本项目不代表可以直接兼容北京国际电影节、其它城市电影节或其它国家电影节的排片表。
- `2026 年上海国际电影节` 官方排片表格式是否与 2025 年一致尚未验证，需要等待官方发布后再对比确认。
- 如果未来官方表格的工作表结构、字段名称、日期/时间格式、影院信息格式发生变化，需要先调整解析规则，再生成可靠的行程报告。

## 主要功能

- 读取官方电影节排片 Excel。
- 读取 XLSX 或 CSV 心愿片单。
- 支持手工交通表和可选高德路线查询。
- 生成仅周末、不请假、请假辅助和保守行程方案。
- 检查影院换场、工作日晚场通勤、上午/下午请假边界、饭点、午夜场和通宵场。
- 生成离线 HTML 报告，包含方案跳转、交通详情抽屉、未核实路线待办和 XLSX 辅助报告。

## 隐私与安全

- 真实 `.env` 文件会被忽略。
- 生成的 `reports/` 输出会被忽略。
- 路线缓存会被忽略。
- 公开仓库只应包含 `.env.example`、模板、示例、源码、测试和文档。

## 已知限制

- 暂不计算票价，除非未来输入数据提供票价信息。
- 不处理购票可用性、售罄或抢票。
- 地图 API 结果只作为规划参考，实际出行前仍需人工确认。
- 没有高德 API 或手工路线明细时，部分通勤段会标记为“未核实路线，使用默认估算”。

## 快速开始

```powershell
python -m pip install -r requirements.txt
Copy-Item .env.example .env
python .\film_festival_planner.py `
  --schedule-xlsx "path\to\festival_schedule.xlsx" `
  --wishlist ".\templates\wishlist_template.xlsx" `
  --year 2025 `
  --output-dir ".\reports"
```
