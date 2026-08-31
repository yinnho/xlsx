use std::collections::HashMap;
use std::io::Read;
use std::path::{Path, PathBuf};

use anyhow::{bail, Context, Result};
use calamine::{Data, Range, Reader};
use clap::{Parser, Subcommand};
use rust_xlsxwriter::{ExcelDateTime, Format, Workbook, Worksheet};
use serde::Deserialize;
use serde_json::Value;

/// xlsx — spreadsheet authoring/reading CLI for agents.
///
/// Fills the one gap pandoc leaves: JSON spec in, .xlsx out; .xlsx in,
/// csv/markdown/json out. No python needed (AginxOS / musl rootfs target).
#[derive(Parser)]
#[command(
    name = "xlsx",
    version,
    about = "Spreadsheet CLI — JSON spec in, xlsx out; xlsx in, csv/md/json out"
)]
struct Cli {
    #[command(subcommand)]
    cmd: Cmd,
}

#[derive(Subcommand)]
enum Cmd {
    /// Build an xlsx file from a JSON spec
    Build {
        /// JSON spec file path, or "-" for stdin
        spec: String,
        /// Output xlsx path (default: <spec stem>.xlsx; required with stdin)
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
    /// Read a sheet as csv, markdown or json
    Read {
        file: PathBuf,
        /// Sheet by name or 1-based index (default: first sheet)
        #[arg(short, long)]
        sheet: Option<String>,
        /// csv | md | json
        #[arg(short = 'f', long, default_value = "csv")]
        format: String,
        /// Print at most N data rows
        #[arg(long)]
        limit: Option<usize>,
    },
    /// List sheets and their dimensions (json)
    Info { file: PathBuf },
    /// Convert a csv file to xlsx
    FromCsv {
        file: PathBuf,
        /// Output xlsx path
        #[arg(short, long)]
        out: PathBuf,
        /// Sheet name (default Sheet1)
        #[arg(long, default_value = "Sheet1")]
        sheet: String,
        /// Don't treat the first row as a styled header
        #[arg(long)]
        no_header: bool,
        /// Keep every cell as text; skip numeric inference
        #[arg(long)]
        strings: bool,
    },
}

// ---------- spec model ----------

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Spec {
    sheets: Vec<SheetSpec>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct SheetSpec {
    name: String,
    /// Rows of cells; each cell is a JSON scalar or {"date"|"datetime"|"url": "..."}
    rows: Vec<Vec<Value>>,
    /// Style first row (bold on blue, freeze, autofilter)
    #[serde(default = "default_true")]
    header: bool,
    /// Column widths in character units
    #[serde(default)]
    widths: Vec<f64>,
    /// Per-column number formats, e.g. {"col": 1, "num_format": "0.00"}
    #[serde(default)]
    formats: Vec<ColFormat>,
    /// Merged ranges in A1 notation, e.g. "A1:D1"
    #[serde(default)]
    merges: Vec<String>,
    /// Freeze pane at this cell, e.g. "A2" (header implies A2)
    #[serde(default)]
    freeze: Option<String>,
    /// Zebra-stripe data rows
    #[serde(default)]
    zebra: bool,
    /// Tab color, e.g. "#4472C4"
    #[serde(default)]
    tab_color: Option<String>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct ColFormat {
    /// 0-based column index
    col: u16,
    /// Excel number format string
    num_format: String,
}

fn default_true() -> bool {
    true
}

impl SheetSpec {
    fn dims(&self) -> (u32, u16) {
        let rows = self.rows.len() as u32;
        let cols = self.rows.iter().map(|r| r.len()).max().unwrap_or(0) as u16;
        (rows, cols)
    }
}

// ---------- A1 notation ----------

fn parse_a1(s: &str) -> Result<(u32, u16)> {
    let s = s.trim();
    let mut col: u32 = 0;
    let mut i = 0;
    for b in s.bytes() {
        if b.is_ascii_alphabetic() {
            col = col
                .checked_mul(26)
                .and_then(|c| c.checked_add((b.to_ascii_uppercase() - b'A' + 1) as u32))
                .context("cell ref column overflow")?;
            i += 1;
        } else {
            break;
        }
    }
    if col == 0 || i >= s.len() {
        bail!("bad cell ref {s:?}: expected like A1 or AB12");
    }
    let row: u32 = s[i..].parse().context("bad cell ref row")?;
    if row == 0 {
        bail!("bad cell ref {s:?}: rows are 1-based");
    }
    Ok((row - 1, (col - 1) as u16))
}

fn parse_range(s: &str) -> Result<(u32, u16, u32, u16)> {
    match s.split_once(':') {
        Some((a, b)) => {
            let (r1, c1) = parse_a1(a)?;
            let (r2, c2) = parse_a1(b)?;
            Ok((r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)))
        }
        None => {
            let (r, c) = parse_a1(s)?;
            Ok((r, c, r, c))
        }
    }
}

// ---------- writing ----------

const HEADER_BG: &str = "#4472C4";
const ZEBRA_BG: &str = "#F2F2F2";

fn build_sheet(ws: &mut Worksheet, sh: &SheetSpec) -> Result<()> {
    ws.set_name(sh.name.as_str())
        .with_context(|| format!("sheet name {:?} rejected", sh.name))?;
    if let Some(color) = &sh.tab_color {
        ws.set_tab_color(color.as_str());
    }

    let header_fmt = Format::new()
        .set_bold()
        .set_font_color("#FFFFFF")
        .set_background_color(HEADER_BG);
    let (_, ncols) = sh.dims();
    let mut num_fmt: HashMap<u16, String> = HashMap::new();
    for f in &sh.formats {
        if f.col < ncols {
            num_fmt.insert(f.col, f.num_format.clone());
        }
    }
    let mut fmt_cache: HashMap<(u16, bool), Format> = HashMap::new();

    for (ri, row) in sh.rows.iter().enumerate() {
        let in_header = sh.header && ri == 0;
        for (ci, cell) in row.iter().enumerate() {
            let ci = ci as u16;
            let fmt: Option<&Format> = if in_header {
                Some(&header_fmt)
            } else {
                let zebra = sh.zebra && ri % 2 == 0;
                if num_fmt.contains_key(&ci) || zebra {
                    Some(fmt_cache.entry((ci, zebra)).or_insert_with(|| {
                        let mut f = Format::new();
                        if let Some(nf) = num_fmt.get(&ci) {
                            f = f.set_num_format(nf.as_str());
                        }
                        if zebra {
                            f = f.set_background_color(ZEBRA_BG);
                        }
                        f
                    }))
                } else {
                    None
                }
            };
            write_cell(ws, ri as u32, ci, cell, fmt)?;
        }
    }

    for (ci, w) in sh.widths.iter().enumerate() {
        ws.set_column_width(ci as u16, *w)
            .with_context(|| format!("width for column {ci}"))?;
    }

    for m in &sh.merges {
        let (r1, c1, r2, c2) = parse_range(m).with_context(|| format!("merge {m:?}"))?;
        let top = sh
            .rows
            .get(r1 as usize)
            .and_then(|r| r.get(c1 as usize))
            .cloned()
            .unwrap_or(Value::Null);
        let display = cell_display(&top);
        let fmt = if sh.header && r1 == 0 {
            header_fmt.clone()
        } else {
            Format::new()
        };
        ws.merge_range(r1, c1, r2, c2, display.as_str(), &fmt)
            .with_context(|| format!("merge {m:?}"))?;
    }

    if let Some(fz) = &sh.freeze {
        let (r, c) = parse_a1(fz).with_context(|| format!("freeze {fz:?}"))?;
        ws.set_freeze_panes(r, c)
            .with_context(|| format!("freeze {fz:?}"))?;
    } else if sh.header {
        ws.set_freeze_panes(1, 0).ok();
    }

    if sh.header {
        let (rows, cols) = sh.dims();
        if rows > 0 && cols > 0 {
            ws.autofilter(0, 0, rows - 1, cols - 1).ok();
        }
    }
    Ok(())
}

fn write_cell(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    v: &Value,
    fmt: Option<&Format>,
) -> Result<()> {
    match v {
        Value::Null => {
            if let Some(f) = fmt {
                ws.write_blank(row, col, f)?;
            }
        }
        Value::Bool(b) => match fmt {
            Some(f) => {
                ws.write_with_format(row, col, *b, f)?;
            }
            None => {
                ws.write(row, col, *b)?;
            }
        },
        Value::Number(n) => {
            let x = n.as_f64().context("number out of range")?;
            match fmt {
                Some(f) => {
                    ws.write_with_format(row, col, x, f)?;
                }
                None => {
                    ws.write(row, col, x)?;
                }
            }
        }
        Value::String(s) => {
            if s.starts_with('=') {
                ws.write_formula(row, col, s.as_str())?;
            } else {
                match fmt {
                    Some(f) => {
                        ws.write_with_format(row, col, s.as_str(), f)?;
                    }
                    None => {
                        ws.write(row, col, s.as_str())?;
                    }
                }
            }
        }
        Value::Object(o) => {
            // Excel 无日期类型=序列数+数字格式；不挂格式读回就是裸数字
            let date_str = o
                .get("date")
                .or_else(|| o.get("datetime"))
                .and_then(Value::as_str);
            if let Some(d) = date_str {
                let dt = ExcelDateTime::parse_from_str(d).with_context(|| {
                    format!("bad date/datetime {d:?}: expected YYYY-MM-DD[ hh:mm[:ss]]")
                })?;
                let num_fmt = if d.contains(':') {
                    "yyyy-mm-dd hh:mm:ss"
                } else {
                    "yyyy-mm-dd"
                };
                ws.write_datetime_with_format(
                    row,
                    col,
                    &dt,
                    &Format::new().set_num_format(num_fmt),
                )?;
            } else if let Some(u) = o.get("url").and_then(Value::as_str) {
                ws.write_url(row, col, u)
                    .with_context(|| format!("bad url {u:?}"))?;
            } else {
                bail!(
                    "unsupported cell object {v}: use {{\"date\"|\"datetime\"|\"url\": \"...\"}}"
                );
            }
        }
        Value::Array(_) => bail!("cell cannot be an array: {v}"),
    }
    Ok(())
}

fn cell_display(v: &Value) -> String {
    match v {
        Value::Null => String::new(),
        Value::Bool(b) => b.to_string(),
        Value::Number(n) => n.to_string(),
        Value::String(s) => s.clone(),
        Value::Object(o) => o
            .get("date")
            .or_else(|| o.get("datetime"))
            .or_else(|| o.get("url"))
            .and_then(Value::as_str)
            .unwrap_or_default()
            .to_string(),
        Value::Array(_) => String::new(),
    }
}

fn save_spec(spec: &Spec, out: &Path) -> Result<()> {
    if spec.sheets.is_empty() {
        bail!("spec has no sheets");
    }
    let mut wb = Workbook::new();
    for sh in &spec.sheets {
        let ws = wb.add_worksheet();
        build_sheet(ws, sh)?;
    }
    wb.save(out)
        .with_context(|| format!("saving {}", out.display()))?;
    let total_rows: usize = spec.sheets.iter().map(|s| s.rows.len()).sum();
    println!(
        "wrote {} ({} sheet{}, {} row{})",
        out.display(),
        spec.sheets.len(),
        if spec.sheets.len() == 1 { "" } else { "s" },
        total_rows,
        if total_rows == 1 { "" } else { "s" }
    );
    Ok(())
}

fn cmd_build(spec_path: &str, out: Option<&Path>) -> Result<()> {
    let text = if spec_path == "-" {
        let mut s = String::new();
        std::io::stdin()
            .read_to_string(&mut s)
            .context("reading spec from stdin")?;
        s
    } else {
        std::fs::read_to_string(spec_path).with_context(|| format!("reading spec {spec_path:?}"))?
    };
    let spec: Spec = serde_json::from_str(&text).context("parsing spec JSON")?;
    let out = match out {
        Some(p) => p.to_path_buf(),
        None => {
            if spec_path == "-" {
                bail!("stdin spec requires -o <out.xlsx>");
            }
            Path::new(spec_path).with_extension("xlsx")
        }
    };
    save_spec(&spec, &out)
}

// ---------- reading ----------

fn open_range(file: &Path, sheet: Option<&str>) -> Result<(String, Range<Data>)> {
    let mut wb = calamine::open_workbook_auto(file)
        .with_context(|| format!("opening {}", file.display()))?;
    let names = wb.sheet_names();
    if names.is_empty() {
        bail!("{} has no sheets", file.display());
    }
    let name = match sheet {
        None => names[0].clone(),
        Some(sel) => {
            if let Ok(idx) = sel.parse::<usize>() {
                if idx >= 1 && idx <= names.len() {
                    names[idx - 1].clone()
                } else {
                    bail!("sheet index {idx} out of range (1..={})", names.len());
                }
            } else if names.iter().any(|n| n == sel) {
                sel.to_string()
            } else {
                bail!("no sheet named {sel:?}; available: {names:?}");
            }
        }
    };
    let range = wb
        .worksheet_range(&name)
        .with_context(|| format!("reading sheet {name:?}"))?;
    Ok((name, range))
}

/// "2026-08-01 00:00:00" → "2026-08-01"（午夜时间不展示）
fn trim_midnight(s: &str) -> String {
    s.strip_suffix(" 00:00:00").unwrap_or(s).to_string()
}

fn data_display(d: &Data) -> String {
    match d {
        Data::Empty => String::new(),
        Data::String(s) => s.clone(),
        Data::Float(x) => {
            if x.fract() == 0.0 && x.abs() < 1e15 {
                format!("{}", *x as i64)
            } else {
                format!("{x}")
            }
        }
        Data::Int(x) => x.to_string(),
        Data::Bool(b) => b.to_string(),
        Data::DateTime(dt) => dt
            .as_datetime()
            .map(|t| trim_midnight(&t.to_string()))
            .unwrap_or_else(|| dt.to_string()),
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
        Data::Error(e) => format!("#ERR:{e}"),
    }
}

fn data_json(d: &Data) -> Value {
    match d {
        Data::Empty => Value::Null,
        Data::String(s) => Value::String(s.clone()),
        Data::Float(x) => {
            if x.fract() == 0.0 && x.abs() < 9e15 {
                serde_json::json!(*x as i64)
            } else {
                serde_json::json!(x)
            }
        }
        Data::Int(x) => serde_json::json!(x),
        Data::Bool(b) => Value::Bool(*b),
        Data::DateTime(dt) => match dt.as_datetime() {
            Some(t) => Value::String(trim_midnight(&t.to_string())),
            None => Value::String(dt.to_string()),
        },
        Data::DateTimeIso(s) | Data::DurationIso(s) => Value::String(s.clone()),
        Data::Error(e) => Value::String(format!("#ERR:{e}")),
    }
}

fn rows_of(range: &Range<Data>, limit: Option<usize>) -> Vec<Vec<Data>> {
    let mut out: Vec<Vec<Data>> = Vec::new();
    for row in range.rows() {
        out.push(row.to_vec());
        if let Some(n) = limit {
            if out.len() >= n {
                break;
            }
        }
    }
    out
}

fn cmd_read(file: &Path, sheet: Option<&str>, format: &str, limit: Option<usize>) -> Result<()> {
    let (_name, range) = open_range(file, sheet)?;
    let rows = rows_of(&range, limit);
    let ncols = rows.iter().map(|r| r.len()).max().unwrap_or(0);
    match format {
        "csv" => {
            let mut w = csv::WriterBuilder::new().from_writer(std::io::stdout());
            for row in &rows {
                let rec: Vec<String> = (0..ncols)
                    .map(|i| row.get(i).map(data_display).unwrap_or_default())
                    .collect();
                w.write_record(rec).context("writing csv row")?;
            }
            w.flush().context("flushing csv")?;
        }
        "md" => {
            for (ri, row) in rows.iter().enumerate() {
                let cells: Vec<String> = (0..ncols)
                    .map(|i| {
                        row.get(i)
                            .map(data_display)
                            .unwrap_or_default()
                            .replace('|', "\\|")
                            .replace('\n', "<br>")
                    })
                    .collect();
                println!("| {} |", cells.join(" | "));
                if ri == 0 {
                    println!("|{}|", vec!["-"; ncols].join("|"));
                }
            }
        }
        "json" => {
            let all: Vec<Vec<Value>> = rows
                .iter()
                .map(|row| {
                    (0..ncols)
                        .map(|i| row.get(i).map(data_json).unwrap_or(Value::Null))
                        .collect()
                })
                .collect();
            println!("{}", serde_json::to_string(&all)?);
        }
        other => bail!("unknown format {other:?}: use csv | md | json"),
    }
    Ok(())
}

fn cmd_info(file: &Path) -> Result<()> {
    let mut wb = calamine::open_workbook_auto(file)
        .with_context(|| format!("opening {}", file.display()))?;
    let names = wb.sheet_names();
    let mut sheets = Vec::new();
    for name in &names {
        let dims = wb
            .worksheet_range(name)
            .ok()
            .map(|r| {
                let (rows, cols) = r.get_size();
                serde_json::json!({"name": name, "rows": rows, "cols": cols})
            })
            .unwrap_or_else(|| serde_json::json!({"name": name, "rows": null, "cols": null}));
        sheets.push(dims);
    }
    println!(
        "{}",
        serde_json::to_string(
            &serde_json::json!({"path": file.display().to_string(), "sheets": sheets})
        )?
    );
    Ok(())
}

// ---------- csv in ----------

fn infer_value(s: &str) -> Value {
    if s.is_empty() {
        return Value::Null;
    }
    if let Ok(i) = s.parse::<i64>() {
        return serde_json::json!(i);
    }
    if let Ok(f) = s.parse::<f64>() {
        if f.is_finite() {
            return serde_json::json!(f);
        }
    }
    Value::String(s.to_string())
}

fn cmd_from_csv(
    file: &Path,
    out: &Path,
    sheet: &str,
    no_header: bool,
    strings: bool,
) -> Result<()> {
    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .from_path(file)
        .with_context(|| format!("reading csv {}", file.display()))?;
    let mut rows: Vec<Vec<Value>> = Vec::new();
    for rec in rdr.records() {
        let rec = rec.with_context(|| format!("parsing csv {}", file.display()))?;
        rows.push(
            rec.iter()
                .map(|s| {
                    if strings {
                        Value::String(s.to_string())
                    } else {
                        infer_value(s)
                    }
                })
                .collect(),
        );
    }
    if rows.is_empty() {
        bail!("csv {} has no data rows", file.display());
    }
    let spec = Spec {
        sheets: vec![SheetSpec {
            name: sheet.to_string(),
            rows,
            header: !no_header,
            widths: Vec::new(),
            formats: Vec::new(),
            merges: Vec::new(),
            freeze: None,
            zebra: false,
            tab_color: None,
        }],
    };
    save_spec(&spec, out)
}

fn main() -> Result<()> {
    let cli = Cli::parse();
    match cli.cmd {
        Cmd::Build { spec, out } => cmd_build(&spec, out.as_deref()),
        Cmd::Read {
            file,
            sheet,
            format,
            limit,
        } => cmd_read(&file, sheet.as_deref(), &format, limit),
        Cmd::Info { file } => cmd_info(&file),
        Cmd::FromCsv {
            file,
            out,
            sheet,
            no_header,
            strings,
        } => cmd_from_csv(&file, &out, &sheet, no_header, strings),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a1_parsing() {
        assert_eq!(parse_a1("A1").unwrap(), (0, 0));
        assert_eq!(parse_a1("b2").unwrap(), (1, 1));
        assert_eq!(parse_a1("AB12").unwrap(), (11, 27));
        assert_eq!(parse_a1("AA1").unwrap(), (0, 26));
        assert!(parse_a1("A0").is_err());
        assert!(parse_a1("1A").is_err());
        assert!(parse_a1("").is_err());
        assert!(parse_a1("A").is_err());
    }

    #[test]
    fn range_parsing() {
        assert_eq!(parse_range("A1:D4").unwrap(), (0, 0, 3, 3));
        assert_eq!(parse_range("D4:A1").unwrap(), (0, 0, 3, 3));
        assert_eq!(parse_range("B2").unwrap(), (1, 1, 1, 1));
    }

    #[test]
    fn inference() {
        assert_eq!(infer_value("12"), serde_json::json!(12));
        assert_eq!(infer_value("-3.5"), serde_json::json!(-3.5));
        assert_eq!(infer_value("007"), serde_json::json!(7)); // documented caveat
        assert_eq!(infer_value(""), Value::Null);
        assert_eq!(infer_value("nan"), Value::String("nan".into()));
        assert_eq!(infer_value("true"), Value::String("true".into()));
    }

    #[test]
    fn display_strings() {
        assert_eq!(
            cell_display(&serde_json::json!({"date": "2026-08-31"})),
            "2026-08-31"
        );
        assert_eq!(cell_display(&serde_json::json!("x")), "x");
        assert_eq!(cell_display(&Value::Null), "");
    }
}
