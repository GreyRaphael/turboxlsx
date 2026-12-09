# turboxlsx

**简体中文** | [English](https://github.com/GreyRaphael/turboxlsx/blob/main/README-rust-en.md) | [Python 文档 (`pip install turboxlsx`)](https://github.com/GreyRaphael/turboxlsx/blob/main/README.md)

纯 Rust 高性能 `.xlsx` 读写库，基于 `rawzip`、`flate2`（`zlib-rs` SIMD）、`rayon`、`memchr`、`itoa`、`zmij`、`fast-float2` 与 `memmap2` 构建，专注纯数据场景的极致吞吐与低内存占用。

## 核心特性

- **纯 Rust 零 C 依赖**：无任何 C/C++ 工具链依赖，跨 Linux / macOS / Windows（x86_64 & aarch64）原生启用 SIMD 加速（`zlib-rs`、`memchr`、`crc32fast`、`zmij`）。
- **超高速写入**：
  - 列式 SoA 紧凑存储（`ColumnData`）+ 连续内存字符串池（`StringArena`）。
  - 热路径零堆分配 XML 字节流生成（`itoa` + `zmij` + `memchr` 快速转义）。
  - 恒定 `O(1)` 未压缩内存的流式行写入（`WorkbookWriter::write_row`）。
  - 多 Sheet 自动启用 `rayon` + `zlib-rs` 多核并行压缩。
  - 零热路径开销的实用选项：`freeze_panes`（冻结窗格）、`auto_filter`（自动筛选）、`col_widths`（列宽）、`hidden`（隐藏表）、`tab_color`（标签色）及原生 Excel 日期序列号。
- **超高速读取**：
  - 惰性秒开元信息（< 1 ms）：`sheet_names()`、`sheet_states()`、`defined_names()`、`sheet_dimension()`。
  - 字节流 XML 状态机（`SheetScanner`），支持 `start_row..end_row` 流式解压早停与 `columns` 列投影过滤。
  - 多 Sheet `rayon` 并行读取（`read_sheets_parallel`）。
  - 连续内存 `SharedStrings` Arena、Excel 1900/1904 日期自动识别（`dates: true/false`），以及合并单元格元信息与单遍自动填充（`merged_cells` / `fill_merged`）。

## 安装

```bash
cargo add turboxlsx
```

默认配置（`default = []`）**不包含任何 Python / PyO3 依赖**，可在任意纯 Rust 环境中直接编译使用。

## 快速开始

### 1. 列式并行写入与流式行写入

```rust
use turboxlsx::{
    CellValue, ColumnData, NanPolicy, SheetOptions, StringArena, WorkbookWriter,
};

fn main() -> turboxlsx::Result<()> {
    // compression_level: 0(不压缩极速) ~ 9，推荐 1；shared_strings: false(inlineStr 最快)
    let mut wb = WorkbookWriter::new(1, false, NanPolicy::Empty)?;

    // Sheet 1：列式批量模式（多 Sheet 自动多核并行压缩）
    let opts = SheetOptions {
        freeze_panes: Some((1, 0)),              // 冻结首行表头
        auto_filter: true,                       // 开启自动筛选
        col_widths: vec![(0, 12.0), (1, 16.0), (2, 20.0)],
        tab_color: Some("FF1F4E78".into()),      // 8 位 ARGB 标签色
        hidden: false,
    };
    let s0 = wb.add_sheet_with_options(
        "Metrics",
        vec!["id".into(), "score".into(), "city".into()],
        opts,
    )?;
    wb.add_column(s0, ColumnData::Ints(vec![1, 2, 3]), None)?;
    wb.add_column(s0, ColumnData::Floats(vec![98.5, f64::NAN, 92.25]), None)?;
    let mut cities = StringArena::with_capacity(3, 8);
    cities.push("Shanghai");
    cities.push("Beijing");
    cities.push_none();
    wb.add_column(s0, ColumnData::Strings(cities), None)?;

    // Sheet 2：流式行写模式（恒定 O(1) 未压缩内存）
    let s1 = wb.add_sheet("Logs", vec!["step".into(), "msg".into()])?;
    wb.write_row(s1, &[CellValue::Int(1), CellValue::Str("started".into())])?;
    wb.write_row(s1, &[CellValue::Int(2), CellValue::Str("done".into())])?;

    // 写入磁盘，或调用 `wb.save_to_bytes()?` 直接导出 Vec<u8>
    wb.save_to_file("report.xlsx")?;
    Ok(())
}
```

### 2. 惰性打开、早停部分读、多核并行读与合并单元格填充

```rust
use turboxlsx::{ParsedCell, ReadOptions, WorkbookReader};

fn main() -> turboxlsx::Result<()> {
    // 基于 mmap 惰性秒开（< 1 ms，不解压工作表内容）
    let wb = WorkbookReader::open_path("report.xlsx")?;
    println!("工作表列表: {:?}", wb.sheet_names());
    println!("表 0 维度估算: {:?}", wb.sheet_dimension(0)?);

    // 早停行区间 + 列投影 + 合并单元格自动填充
    let opts = ReadOptions {
        start_row: 1,
        end_row: Some(100),
        columns: Some(vec![0, 2]),
        skip_empty: false,
        dates: true,
        fill_merged: true,
    };
    let (rows, _width) = wb.read_all_rows(0, opts)?;
    let sst = wb.sst();
    for row in &rows {
        for cell in &row.cells {
            if let ParsedCell::Sst(idx) = cell {
                let _s: Option<&str> = sst.get(*idx as usize);
            }
        }
    }

    // 多 Sheet rayon 并行读取
    let all_indices: Vec<usize> = (0..wb.sheet_count()).collect();
    let all_sheets = wb.read_sheets_parallel(&all_indices, &ReadOptions::default())?;
    println!("并行读取了 {} 张工作表", all_sheets.len());

    // 恒定内存逐行流式扫描
    let mut scanner = wb.open_sheet_scanner(0, ReadOptions::default())?;
    while let Some(row) = scanner.next_row()? {
        let _ = row.row_idx;
    }
    Ok(())
}
```

## 开源协议

BSD-3-Clause
