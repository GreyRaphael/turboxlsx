# turboxlsx

**简体中文** | [English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-rust-en.md) | [Python 文档 (`pip install turboxlsx`)](https://github.com/GreyRaphael/turboxlsx/blob/main/README.md)

纯 Rust 高性能 `.xlsx` 读写库，基于 `rawzip`、`flate2`（`zlib-rs` SIMD）、`rayon`、`memchr`、`itoa`、`zmij`、`fast-float2` 与 `memmap2` 构建，专注纯数据场景的极致吞吐与低内存占用。

## 核心特性

- **纯 Rust 零 C 依赖**：无任何 C/C++ 工具链依赖，跨 Linux / macOS / Windows（x86_64 & aarch64）原生启用 SIMD 加速（`zlib-rs`、`memchr`、`crc32fast`、`zmij`）。
- **超高速写入**：列式 SoA 紧凑存储（`ColumnData`）、连续内存字符串池（`StringArena`）、零堆分配 XML 字节流生成（`itoa` + `zmij`）、恒定 `O(1)` 未压缩内存流式行写、多 Sheet `rayon` + `zlib-rs` 并行压缩。
- **超高速读取**：惰性秒开元信息（< 1 ms）、流式解压早停（`start_row..end_row`）、列投影过滤（`columns`）、多 Sheet `rayon` 并行读取、连续 `SharedStrings` Arena、Excel 1900/1904 日期识别与合并单元格自动填充。

## 安装

```bash
cargo add turboxlsx
```

默认配置（`default = []`）**不包含任何 Python / PyO3 依赖**，可在任意纯 Rust 环境中直接编译使用。

---

## API 参数详解

### 1. 读取：`WorkbookReader` & `ReadOptions`

#### 打开与元信息方法（惰性秒开，不解压工作表）

| 方法 | 说明 |
|---|---|
| `WorkbookReader::open_path(path: impl AsRef<Path>) -> Result<Self>` | 打开磁盘 `.xlsx` 文件（≥256 KB 自动启用 `mmap` 零拷贝） |
| `WorkbookReader::open_bytes(bytes: Vec<u8>) -> Result<Self>` | 从内存字节切片直接打开 `.xlsx` |
| `sheet_names(&self) -> Vec<&str>` | 获取所有工作表名称 |
| `sheet_states(&self) -> Vec<(&str, &str)>` | 获取各工作表可见状态（`"visible"` / `"hidden"` / `"veryHidden"`） |
| `defined_names(&self) -> &[(String, String)]` | 获取工作簿命名区域定义 |
| `sheet_count(&self) -> usize` | 获取工作表数量 |
| `resolve_sheet_index_by_name(&self, name: &str) -> Result<usize>` | 按工作表名称查找 0-based 下标 |
| `sheet_dimension(&self, sheet_idx: usize) -> Result<Option<(usize, usize)>>` | 读取 `<dimension>` 快速估算 `(rows, cols)`（不扫描正文） |
| `read_header_strings(&self, sheet_idx: usize, row_idx: usize) -> Result<Vec<String>>` | 早停读取指定行并转为字符串列表（常用于表头探测与按列名映射下标） |
| `merged_cells(&self, sheet_idx: usize) -> Result<Vec<(usize, usize, usize, usize)>>` | 解析合并单元格 0-based 闭区间 `(start_row, start_col, end_row, end_col)` |
| `sst(&self) -> &SharedStrings` | 获取懒加载的共享字符串表（通过 `sst.get(idx)` 解出 `ParsedCell::Sst(idx)`） |

#### 数据读取方法

| 方法 | 说明 |
|---|---|
| `read_all_rows(&self, sheet_idx: usize, opts: ReadOptions) -> Result<(Vec<ParsedRow>, usize)>` | 读取单个工作表匹配的所有行（自动对齐矩形宽度 `width`） |
| `read_sheets_parallel(&self, sheet_indices: &[usize], opts: &ReadOptions) -> Result<Vec<(String, Vec<ParsedRow>, usize)>>` | 使用 `rayon` 多核并行解压并解析多张工作表 |
| `open_sheet_scanner(&self, sheet_idx: usize, opts: ReadOptions) -> Result<SheetScanner>` | 打开恒定内存流式行扫描器，通过 `scanner.next_row()?` 逐行迭代 |

#### `ReadOptions` 字段说明

| 字段 | 类型 | 默认值 | 说明 |
|---|---|---|---|
| `start_row` | `usize` | `0` | 起始行号（0-based，包含）；跳过前面的行不分配单元格内存 |
| `end_row` | `Option<usize>` | `None` | 结束行号（0-based，不包含）；到达后**立刻中止 Deflate 流解压**（早停） |
| `columns` | `Option<Vec<usize>>` | `None` | 0-based 列下标投影（保留指定顺序），未选中列在 XML 层直接跳过 |
| `skip_empty` | `bool` | `false` | 是否跳过全空行 / 仅含样式的空白行 |
| `dates` | `bool` | `true` | `true` 时结合 `styles.xml` 将 Excel 日期解析为 `ParsedCell::Date(ExcelDateTime)`；`false` 返回原始数值 |
| `fill_merged` | `bool` | `false` | `true` 时在单遍流中解析 `<mergeCells>` 并自动回填合并区域的值（默认 `false` 零开销） |

#### `ParsedCell` 枚举变体

| 变体 | 说明 |
|---|---|
| `ParsedCell::Empty` | 空单元格 |
| `ParsedCell::Int(i64)` | 整数单元格（无小数点/科学计数法且在 `i64` 范围内） |
| `ParsedCell::Float(f64)` | 浮点单元格（由 `fast-float2` 解析） |
| `ParsedCell::Bool(bool)` | 布尔单元格（`t="b"`） |
| `ParsedCell::Sst(u32)` | 共享字符串索引（通过 `wb.sst().get(idx as usize)` 获取 `&str`，零克隆） |
| `ParsedCell::Str(String)` | 内联字符串（`inlineStr`）、公式字符串结果（`str`）或错误码（如 `#DIV/0!`） |
| `ParsedCell::Date(ExcelDateTime)` | 日期 / 日期时间（`dates: true` 时触发，含 `Date` 与 `DateTime` 两种变体） |

---

### 2. 写入：`WorkbookWriter`、`SheetOptions` & `ColumnData`

#### 构造与核心方法

| 方法 | 参数与说明 |
|---|---|
| `WorkbookWriter::new(compression_level: u32, shared_strings: bool, nan_policy: NanPolicy)` | 创建写入器：`compression_level` 取 `0..=9`（`0` 不压缩极速，`1` 速度/体积最佳甜点）；`shared_strings` 为 `false` 时走 `inlineStr` 且支持多核并行压缩；`nan_policy` 可选 `NanPolicy::Empty`（默认空单元格）或 `NanPolicy::Error`（报错） |
| `WorkbookWriter::with_options(compression_level, shared_strings, native_dates, nan_policy)` | 同上，额外指定 `native_dates: bool` |
| `add_sheet(&mut self, name: &str, headers: Vec<String>) -> Result<usize>` | 添加工作表并返回 0-based `sheet_idx`（自动校验表名合法性与重名） |
| `add_sheet_with_options(&mut self, name: &str, headers: Vec<String>, options: SheetOptions) -> Result<usize>` | 添加带冻结窗格、筛选、列宽、隐藏、标签色配置的工作表 |
| `add_column(&mut self, sheet_idx: usize, col: ColumnData, header: Option<String>) -> Result<()>` | **列式模式**：追加一列强类型数据（`header` 可选，支持覆盖/追加表头） |
| `write_row(&mut self, sheet_idx: usize, cells: &[CellValue]) -> Result<()>` | **流式行写模式**：立即格式化并流式压缩当前行，恒定 `O(1)` 未压缩内存 |
| `save_to_file(&mut self, path: impl AsRef<Path>) -> Result<()>` | 完成压缩并写入磁盘文件（多 Sheet 列式表自动通过 `rayon` 并行压缩） |
| `save_to_bytes(&mut self) -> Result<Vec<u8>>` | 完成压缩并直接返回内存 `.xlsx` 字节 `Vec<u8>` |

> **模式约束**：同一个 Sheet 只能选择**列式模式（`add_column`）**或**流式行写模式（`write_row`）**之一，混用会返回 `Err`；同一个 `WorkbookWriter` 下不同 Sheet 可各自自由选择。

#### `SheetOptions` 字段说明

| 字段 | 类型 | 默认值 | 说明 |
|---|---|---|---|
| `freeze_panes` | `Option<(usize, usize)>` | `None` | 冻结 `(rows, cols)`：如 `Some((1, 0))` 冻结首行、`Some((1, 1))` 冻结首行+首列 |
| `auto_filter` | `bool` | `false` | 是否在整张数据区域开启 Excel 自动筛选 |
| `col_widths` | `Vec<(usize, f64)>` | `vec![]` | 手动设置列宽列表，元素为 `(0-based 列下标, 宽度)` |
| `hidden` | `bool` | `false` | 是否隐藏该工作表 |
| `tab_color` | `Option<String>` | `None` | 8 位十六进制 ARGB 标签色（如 `"FF1F4E78"`，可用 `turboxlsx::writer::xml_gen::normalize_tab_color("#1F4E78")?` 归一化） |

#### `ColumnData`（列式存储）与 `CellValue`（行式/混合单元）

| `ColumnData` 变体 | 说明 |
|---|---|
| `Ints(Vec<i64>)` / `OptInts(Vec<Option<i64>>)` | 紧凑 64 位整数列 / 可空整数列 |
| `Floats(Vec<f64>)` / `OptFloats(Vec<Option<f64>>)` | 紧凑 64 位浮点列 / 可空浮点列 |
| `Bools(Vec<bool>)` / `OptBools(Vec<Option<bool>>)` | 布尔列 / 可空布尔列 |
| `Strings(StringArena)` | 单块连续内存的可空字符串列（`push(&str)` / `push_none()`） |
| `Dates(Vec<Option<i64>>)` / `DateTimes(Vec<Option<f64>>)` | 原生 Excel 日期 / 日期时间序列号列（搭配 `util::date::date_to_excel_serial` / `datetime_to_excel_serial`） |
| `Mixed(Vec<CellValue>)` | 混合类型列（支持 `Empty`、`Int(i64)`、`Float(f64)`、`Bool(bool)`、`Str(String)`、`Date(i64)`、`DateTime(f64)`） |

---

## 完整示例

### 1. 列式并行写入 + 流式行写入 + 原生日期

```rust
use turboxlsx::util::date::{date_to_excel_serial, datetime_to_excel_serial};
use turboxlsx::{
    CellValue, ColumnData, NanPolicy, SheetOptions, StringArena, WorkbookWriter,
};

fn main() -> turboxlsx::Result<()> {
    let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty)?;

    // Sheet 1：列式批量模式（冻结首行 + 自动筛选 + 列宽 + 标签色 + 原生日期）
    let opts = SheetOptions {
        freeze_panes: Some((1, 0)),
        auto_filter: true,
        col_widths: vec![(0, 10.0), (1, 14.0), (2, 12.0), (3, 18.0)],
        tab_color: Some("FF1F4E78".into()),
        hidden: false,
    };
    let s0 = wb.add_sheet_with_options(
        "Metrics",
        vec!["id".into(), "day".into(), "score".into(), "city".into()],
        opts,
    )?;
    wb.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None)?;
    wb.add_column(
        s0,
        ColumnData::Dates(vec![
            Some(date_to_excel_serial(2026, 12, 10)),
            Some(date_to_excel_serial(2026, 12, 11)),
            None,
        ]),
        None,
    )?;
    wb.add_column(s0, ColumnData::Floats(vec![98.5, f64::NAN, 92.25]), None)?;
    let mut cities = StringArena::with_capacity(3, 8);
    cities.push("Shanghai");
    cities.push("Beijing");
    cities.push_none();
    wb.add_column(s0, ColumnData::Strings(cities), None)?;

    // Sheet 2：流式行写模式（恒定 O(1) 未压缩内存）
    let s1 = wb.add_sheet("Logs", vec!["ts".into(), "msg".into()])?;
    let ts = datetime_to_excel_serial(2026, 12, 10, 9, 30, 0, 0);
    wb.write_row(s1, &[CellValue::DateTime(ts), CellValue::Str("started".into())])?;
    wb.write_row(s1, &[CellValue::DateTime(ts), CellValue::Str("done".into())])?;

    // 写入磁盘，或调用 `wb.save_to_bytes()?` 直接导出 Vec<u8>
    wb.save_to_file("report.xlsx")?;
    Ok(())
}
```

### 2. 惰性打开、早停部分读、多核并行读与合并单元格填充

```rust
use turboxlsx::{ParsedCell, ReadOptions, WorkbookReader};

fn main() -> turboxlsx::Result<()> {
    // 1) 基于 mmap 惰性秒开（< 1 ms，不解压工作表内容）
    let wb = WorkbookReader::open_path("report.xlsx")?;
    println!("工作表列表: {:?}", wb.sheet_names());
    println!("可见状态: {:?}", wb.sheet_states());
    println!("表 0 维度估算: {:?}", wb.sheet_dimension(0)?);
    println!("表 0 表头: {:?}", wb.read_header_strings(0, 0)?);
    println!("表 0 合并单元格: {:?}", wb.merged_cells(0)?);

    // 2) 早停行区间 + 列投影 + 合并单元格自动填充
    let opts = ReadOptions {
        start_row: 1,
        end_row: Some(100),
        columns: Some(vec![0, 1, 3]),
        skip_empty: false,
        dates: true,
        fill_merged: true,
    };
    let (rows, _width) = wb.read_all_rows(0, opts)?;
    let sst = wb.sst();
    for row in &rows {
        for cell in &row.cells {
            match cell {
                ParsedCell::Sst(idx) => {
                    let _s: Option<&str> = sst.get(*idx as usize);
                }
                ParsedCell::Date(dt) => {
                    let _ = dt;
                }
                _ => {}
            }
        }
    }

    // 3) 多 Sheet rayon 并行读取
    let all_indices: Vec<usize> = (0..wb.sheet_count()).collect();
    let all_sheets = wb.read_sheets_parallel(&all_indices, &ReadOptions::default())?;
    println!("并行读取了 {} 张工作表", all_sheets.len());

    // 4) 恒定内存逐行流式扫描
    let mut scanner = wb.open_sheet_scanner(0, ReadOptions::default())?;
    while let Some(row) = scanner.next_row()? {
        let _ = row.row_idx;
    }
    Ok(())
}
```

## 开源协议

BSD-3-Clause
