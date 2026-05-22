# Film Festival Itinerary Planning

一个本地优先的电影节行程规划工具。它读取官方排片 Excel、你的心愿片单和可选交通数据，生成可人工复核的 HTML + Excel 行程报告。

## 适用范围与兼容性声明

本项目目前是基于 `2025 年上海国际电影节官方排片表` 制作和验证的。

这意味着：

- 本项目不代表可以直接兼容北京国际电影节、其它城市电影节或其它国家电影节的排片表。
- `2026 年上海国际电影节` 官方排片表格式是否与 2025 年一致尚未验证，需要等待官方发布后再对比确认。
- 如果未来官方表格的工作表结构、字段名称、日期/时间格式、影院信息格式发生变化，需要先调整解析规则，再生成可靠的行程报告。

当前版本重点解决这些问题：

- 在有限时间里尽量覆盖更多心愿影片。
- 检查场次之间是否来得及换影院。
- 识别工作日晚场、上午/下午请假、跨日场次、午夜/通宵风险。
- 结合饭点判断正常吃饭、简餐或自带干粮。
- 使用高德 API 或手工交通表补充公交、地铁、步行、骑行、打车信息。
- 生成主推荐方案和“不使用未核实路线”的保守方案。

## 安装

需要 Python 3.11+。

```powershell
python -m pip install -r requirements.txt
```

## 输入文件

### 官方排片表

使用电影节官方发布的 Excel 排片表。脚本会读取场次、影片、影院、影厅、地址和见面会信息。

注意：如果官方表只有“6月13日”这种月日格式，运行时必须通过 `--year` 指定年份。

### 心愿片单

推荐复制并填写：

```text
templates\wishlist_template.xlsx
```

字段说明：

- `片名`：中文片名或英文片名，尽量和官方排片表一致。
- `优先级`：`必看` / `想看` / `可妥协`。
- `允许午夜场`：填 `是` 或 `否`。
- `允许通宵场`：填 `是` 或 `否`。
- `备注`：可选。

仓库也保留了 CSV 示例：`examples\wishlist.csv`。在 Windows Excel 里直接编辑 CSV 可能出现中文乱码，所以默认推荐 `.xlsx` 模板。

### 手工交通表（可选）

推荐复制并填写：

```text
templates\manual_travel_template.xlsx
```

字段说明：

- `出发影院`
- `到达影院`
- `公共交通分钟`
- `打车分钟`
- `骑行分钟`
- `步行分钟`
- `距离公里`
- `是否双向`
- `路线明细`

如果不用地图 API，也可以在这里填写 `出发影院=公司`、`到达影院=影院名` 的通勤数据。手工交通表优先级高于地图 API 和默认估算，适合修正地图定位不准或路线不合理的情况。

## 配置 `.env`

复制模板：

```powershell
Copy-Item .env.example .env
```

然后只在本地 `.env` 里填写真实配置。不要提交真实 `.env`。

常用配置：

- `AMAP_API_KEY`：高德 Web 服务 API Key。
- `USE_AMAP`：是否默认启用高德 API。默认 `false`，避免无意消耗额度。
- `ROUTE_API_LIMIT`：路线 API 新请求上限。缓存命中不计入这个数字。
- `ROUTE_PREFETCH_MODE`：路线预取策略，支持 `smart` / `full` / `none`。
- `ROUTE_TIME_BUCKET_MINUTES`：相近出发时间合并查询，默认 15 分钟。
- `WORK_END_TIME`：工作日下班后从公司出发的时间。空值表示不允许工作日晚场。
- `COMPANY_ADDRESS`：公司地址。配置工作日晚场或请假方案时需要填写。
- `AM_LEAVE_END`：上午请假必须赶到公司的时间。空值表示不允许上午请假。
- `PM_LEAVE_START`：下午请假从公司出发的时间。空值表示不允许下午请假。
- `MEAL_MINUTES`：正常吃饭预留时间，默认 45 分钟。
- `SIMPLE_MEAL_MINUTES`：简餐下限，默认 15 分钟。

示例：

```env
WORK_END_TIME=17:30
COMPANY_ADDRESS=你的公司地址
PM_LEAVE_START=13:00
```

命令行参数优先级高于 `.env`。

## 运行

使用高德 API：

```powershell
python .\film_festival_planner.py `
  --schedule-xlsx "path\to\festival_schedule.xlsx" `
  --wishlist ".\templates\wishlist_template.xlsx" `
  --year 2025 `
  --output-dir ".\reports" `
  --use-amap `
  --route-api-limit 1000
```

只使用手工交通表：

```powershell
python .\film_festival_planner.py `
  --schedule-xlsx "path\to\festival_schedule.xlsx" `
  --wishlist ".\templates\wishlist_template.xlsx" `
  --manual-travel ".\templates\manual_travel_template.xlsx" `
  --year 2025 `
  --output-dir ".\reports"
```

输出文件：

- `reports\itinerary_report.html`：主报告，适合浏览和人工复核。
- `reports\itinerary_report.xlsx`：表格版报告。
- `reports\missed_films.csv`：最佳方案未覆盖影片。

`reports/` 会被 Git 忽略，因为里面可能包含个人地址、片单偏好和路线缓存。

## 报告内容

HTML 报告包含：

- 数据概览和规划假设。
- 路线 API 请求统计。
- 方案汇总卡片，可跳转到具体方案。
- 每个方案的详细行程表。
- 交通摘要和可展开的交通详情。
- 未核实路线待办清单，可直接补到手工交通表。
- 保守方案差异和人工复核提醒。

## 当前边界

- 不计算票价，除非官方表或额外输入提供票价数据。
- 不处理购票成功率、售罄、抢票策略。
- 地图 API 结果只作为规划参考，实际出行仍需人工确认。
- 没有地图 Key 或手工交通数据时，不同影院通勤会使用默认估算，并明确标注为未核实路线。
- 公交/地铁线路明细依赖高德 API 或手工交通表的 `路线明细`，不会凭空编造。
- 工作日晚场需要 `WORK_END_TIME` 和 `COMPANY_ADDRESS`。
- 上午/下午请假必须显式配置对应时间；未配置就不允许对应请假类型。

## 测试

```powershell
python -B -m py_compile .\film_festival_planner.py
python -B -m unittest discover -s tests
```

## 发布记录

见 [CHANGELOG.md](CHANGELOG.md)。

## License

MIT License. See [LICENSE](LICENSE).
