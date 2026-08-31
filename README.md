# xlsx — spreadsheet CLI for agents

JSON spec in, `.xlsx` out; `.xlsx` in, csv/markdown/json out. One static
musl binary, no python — fills the one gap pandoc leaves in the
document-generation stack (AginxOS / any musl rootfs).

```
xlsx build spec.json -o out.xlsx     # JSON spec → xlsx
xlsx read out.xlsx [-f csv|md|json]  # sheet → stdout
xlsx info out.xlsx                   # sheets + dims (json)
xlsx from-csv in.csv -o out.xlsx     # csv → xlsx
```

## Spec

```json
{
  "sheets": [
    {
      "name": "Orders",
      "rows": [
        ["订单号", "金额", "日期", "链接"],
        ["A001", 129.5, {"date": "2026-08-01"}, {"url": "https://example.com"}],
        ["A002", 88, null, "=B2*0.9"]
      ],
      "widths": [12, 10, 14, 30],
      "formats": [{"col": 1, "num_format": "0.00"}],
      "merges": ["A1:D1"],
      "freeze": "A2",
      "zebra": true,
      "tab_color": "#4472C4"
    }
  ]
}
```

| 字段 | 默认 | 语义 |
|---|---|---|
| `name` | 必填 | sheet 名（Excel 规则：≤31 字符，禁 `[]:*?/\`）|
| `rows` | 必填 | 二维数组，每个 cell 见下表 |
| `header` | `true` | 首行加粗白字蓝底 + 冻结首行 + 自动筛选 |
| `widths` | 无 | 列宽（字符单位），按列序 |
| `formats` | 无 | 每列数字格式（`col` 从 0 起，`num_format` 为 Excel 格式串）|
| `merges` | 无 | 合并区域，A1 记法 |
| `freeze` | header 时 `A2` | 冻结窗格位置 |
| `zebra` | `false` | 数据行隔行浅灰 |
| `tab_color` | 无 | 标签色 `#RRGGBB` |

Cell 取值：字符串（`=` 开头即公式）/ 数字 / 布尔 / `null`（空白）/
`{"date": "YYYY-MM-DD"}`、`{"datetime": "YYYY-MM-DD hh:mm[:ss]"}`、
`{"url": "https://…"}`。未知字段在 spec 任何层级都会被拒（结构化
报错，方便 agent 自修复）。

## 读回语义

- `read -f csv`：日期出 `YYYY-MM-DD hh:mm:ss`，整值浮点不带 `.0`
- `read -f md`：管道与换行转义（`\|`、`<br>`），首行后补分隔行
- `read -f json`：二维数组；空 cell 为 `null`
- 公式 cell 读回的是缓存值（写档时为 `0`，Excel/LibreOffice 打开
  计算后才是真值）
- `-s` 选 sheet：名字或 1 基序号；`--limit N` 截行

## from-csv 语义

默认数字推断（`10`→整数、`2.5`→浮点；`007` 也会变 `7`——要原样
保留加 `--strings`）。默认首行当表头（`--no-header` 关掉）。

## 安装

agpkg manifest（AginxOS，2026-08-31 实测 sha256）：

```
xlsx  https://github.com/yinnho/xlsx/releases/download/v0.1.0/xlsx-aarch64-unknown-linux-musl 78a6bf454b453a68880d00ea860d0725fa2cf137dedb62a4526a1580fc1f083f
```

或 `cargo install xlsx-cli`。tag push 自动四目标发版（musl 走
cargo-zigbuild，同 agc 管线）。
