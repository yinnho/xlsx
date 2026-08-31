use std::io::Write;
use std::process::Command;

use serde_json::Value;

fn run(args: &[&str]) -> std::process::Output {
    Command::new(env!("CARGO_BIN_EXE_xlsx"))
        .args(args)
        .output()
        .expect("spawn xlsx")
}

fn stdout_json(out: &std::process::Output) -> Value {
    serde_json::from_slice(&out.stdout).expect("stdout is json")
}

fn write_spec(dir: &std::path::Path, body: &str) -> std::path::PathBuf {
    let p = dir.join("spec.json");
    std::fs::write(&p, body).unwrap();
    p
}

fn spec_body() -> String {
    r#"{
  "sheets": [
    {
      "name": "Orders",
      "rows": [
        ["订单号", "金额", "日期", "备注"],
        ["A001", 129.5, {"date": "2026-08-01"}, "first"],
        ["A002", 88, {"date": "2026-08-02"}, null],
        ["A003", true, {"url": "https://example.com"}, "=B2+B3"]
      ],
      "widths": [12, 10, 14, 30],
      "formats": [{"col": 1, "num_format": "0.00"}],
      "zebra": true
    },
    {
      "name": "Plain",
      "header": false,
      "rows": [["x", "y"], ["a|b", "line1\nline2"]]
    }
  ]
}"#
    .to_string()
}

#[test]
fn build_then_read_json_roundtrip() {
    let tmp = tempfile::tempdir().unwrap();
    let spec = write_spec(tmp.path(), &spec_body());
    let out = tmp.path().join("out.xlsx");

    let built = run(&["build", spec.to_str().unwrap(), "-o", out.to_str().unwrap()]);
    assert!(
        built.status.success(),
        "build failed: {}",
        String::from_utf8_lossy(&built.stderr)
    );

    let read = run(&[
        "read",
        out.to_str().unwrap(),
        "-f",
        "json",
        "--sheet",
        "Orders",
    ]);
    assert!(
        read.status.success(),
        "read failed: {}",
        String::from_utf8_lossy(&read.stderr)
    );
    let rows = stdout_json(&read);
    let rows = rows.as_array().unwrap();

    let h: Vec<&str> = rows[0]
        .as_array()
        .unwrap()
        .iter()
        .map(|v| v.as_str().unwrap())
        .collect();
    assert_eq!(h, vec!["订单号", "金额", "日期", "备注"]);

    let r1 = rows[1].as_array().unwrap();
    assert_eq!(r1[0], "A001");
    assert_eq!(r1[1], 129.5);
    assert_eq!(r1[2], "2026-08-01");

    let r2 = rows[2].as_array().unwrap();
    assert_eq!(r2[1], 88);
    assert_eq!(r2[3], Value::Null);

    let r3 = rows[3].as_array().unwrap();
    assert_eq!(r3[1], true);
    // formula cell: rust_xlsxwriter caches 0 until Excel/other tool evaluates
    assert_eq!(r3[3], 0);
}

#[test]
fn read_csv_default_and_sheet_index() {
    let tmp = tempfile::tempdir().unwrap();
    let spec = write_spec(tmp.path(), &spec_body());
    let out = tmp.path().join("out.xlsx");
    assert!(
        run(&["build", spec.to_str().unwrap(), "-o", out.to_str().unwrap()])
            .status
            .success()
    );

    let read = run(&["read", out.to_str().unwrap()]);
    assert!(read.status.success());
    let text = String::from_utf8(read.stdout).unwrap();
    assert!(text.starts_with("订单号,金额,日期,备注"), "got: {text}");
    assert!(text.contains("129.5"));

    // second sheet via 1-based index
    let read2 = run(&["read", out.to_str().unwrap(), "-s", "2"]);
    assert!(read2.status.success());
    let text2 = String::from_utf8(read2.stdout).unwrap();
    assert!(text2.contains("a|b"), "got: {text2}");
}

#[test]
fn read_markdown_escapes() {
    let tmp = tempfile::tempdir().unwrap();
    let spec = write_spec(tmp.path(), &spec_body());
    let out = tmp.path().join("out.xlsx");
    assert!(
        run(&["build", spec.to_str().unwrap(), "-o", out.to_str().unwrap()])
            .status
            .success()
    );

    let read = run(&["read", out.to_str().unwrap(), "-f", "md", "-s", "Plain"]);
    assert!(read.status.success());
    let md = String::from_utf8(read.stdout).unwrap();
    assert!(md.contains("a\\|b"), "pipe not escaped: {md}");
    assert!(md.contains("line1<br>line2"), "newline not escaped: {md}");
    assert!(md.contains("|-|-|"), "missing separator: {md}");
}

#[test]
fn info_lists_sheets() {
    let tmp = tempfile::tempdir().unwrap();
    let spec = write_spec(tmp.path(), &spec_body());
    let out = tmp.path().join("out.xlsx");
    assert!(
        run(&["build", spec.to_str().unwrap(), "-o", out.to_str().unwrap()])
            .status
            .success()
    );

    let info = run(&["info", out.to_str().unwrap()]);
    assert!(
        info.status.success(),
        "{}",
        String::from_utf8_lossy(&info.stderr)
    );
    let v = stdout_json(&info);
    let sheets = v["sheets"].as_array().unwrap();
    assert_eq!(sheets.len(), 2);
    assert_eq!(sheets[0]["name"], "Orders");
    assert_eq!(sheets[0]["rows"], 4);
    assert_eq!(sheets[0]["cols"], 4);
}

#[test]
fn from_csv_roundtrip_with_inference() {
    let tmp = tempfile::tempdir().unwrap();
    let csvp = tmp.path().join("in.csv");
    std::fs::write(
        &csvp,
        "name,score,note\nalice,10,ok\nbob,2.5,\"has, comma\"\n",
    )
    .unwrap();
    let out = tmp.path().join("conv.xlsx");

    let conv = run(&[
        "from-csv",
        csvp.to_str().unwrap(),
        "-o",
        out.to_str().unwrap(),
    ]);
    assert!(
        conv.status.success(),
        "{}",
        String::from_utf8_lossy(&conv.stderr)
    );

    let read = run(&["read", out.to_str().unwrap()]);
    assert!(read.status.success());
    let text = String::from_utf8(read.stdout).unwrap();
    assert!(text.contains("name,score,note"));
    assert!(text.contains("alice,10,ok"));
    assert!(
        text.contains("bob,2.5,\"has, comma\""),
        "quoting lost: {text}"
    );

    // numbers are numbers in json view
    let read = run(&["read", out.to_str().unwrap(), "-f", "json"]);
    let rows = stdout_json(&read);
    assert_eq!(rows[1][1], 10);
    assert_eq!(rows[2][1], 2.5);
}

#[test]
fn from_csv_strings_flag() {
    let tmp = tempfile::tempdir().unwrap();
    let csvp = tmp.path().join("in.csv");
    std::fs::write(&csvp, "v\n007\n").unwrap();
    let out = tmp.path().join("s.xlsx");
    assert!(run(&[
        "from-csv",
        csvp.to_str().unwrap(),
        "-o",
        out.to_str().unwrap(),
        "--strings"
    ])
    .status
    .success());
    let read = run(&["read", out.to_str().unwrap(), "-f", "json"]);
    let rows = stdout_json(&read);
    assert_eq!(rows[1][0], "007");
}

#[test]
fn bad_inputs_fail_with_message() {
    let tmp = tempfile::tempdir().unwrap();

    // unknown spec field → structured error (deny_unknown_fields)
    let spec = write_spec(
        tmp.path(),
        r#"{"sheets":[{"name":"S","rows":[[1]],"typo":1}]}"#,
    );
    let out = run(&["build", spec.to_str().unwrap()]);
    assert!(!out.status.success());
    let err = String::from_utf8_lossy(&out.stderr);
    assert!(
        err.contains("typo") || err.contains("unknown"),
        "err: {err}"
    );

    // sheet name too long (>31 chars)
    let long = "x".repeat(32);
    let body = format!(r#"{{"sheets":[{{"name":"{long}","rows":[[1]]}}]}}"#);
    let spec2 = write_spec(tmp.path(), &body);
    let out2 = run(&["build", spec2.to_str().unwrap()]);
    assert!(!out2.status.success());

    // reading missing sheet
    let spec3 = write_spec(tmp.path(), r#"{"sheets":[{"name":"S","rows":[[1]]}]}"#);
    let f = tmp.path().join("o.xlsx");
    assert!(
        run(&["build", spec3.to_str().unwrap(), "-o", f.to_str().unwrap()])
            .status
            .success()
    );
    let out3 = run(&["read", f.to_str().unwrap(), "-s", "Nope"]);
    assert!(!out3.status.success());
    assert!(String::from_utf8_lossy(&out3.stderr).contains("available"));
}

#[test]
fn merges_freeze_tabcolor_build_ok() {
    let tmp = tempfile::tempdir().unwrap();
    let body = r##"{
      "sheets": [{
        "name": "M",
        "rows": [["Title", null, null], ["a", 1, 2]],
        "merges": ["A1:C1"],
        "freeze": "B2",
        "tab_color": "#CC0000",
        "header": false
      }]
    }"##;
    let spec = write_spec(tmp.path(), body);
    let out = tmp.path().join("m.xlsx");
    let built = run(&["build", spec.to_str().unwrap(), "-o", out.to_str().unwrap()]);
    assert!(
        built.status.success(),
        "{}",
        String::from_utf8_lossy(&built.stderr)
    );
    let read = run(&["read", out.to_str().unwrap()]);
    assert!(read.status.success());
    let text = String::from_utf8(read.stdout).unwrap();
    assert!(text.contains("Title"), "got {text}");
}

#[test]
fn stdin_spec_works() {
    let tmp = tempfile::tempdir().unwrap();
    let out = tmp.path().join("stdin.xlsx");
    let mut child = Command::new(env!("CARGO_BIN_EXE_xlsx"))
        .args(["build", "-", "-o", out.to_str().unwrap()])
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .unwrap();
    child
        .stdin
        .as_mut()
        .unwrap()
        .write_all(br#"{"sheets":[{"name":"S","rows":[[1,2]]}]}"#)
        .unwrap();
    let res = child.wait_with_output().unwrap();
    assert!(
        res.status.success(),
        "{}",
        String::from_utf8_lossy(&res.stderr)
    );
    assert!(out.exists());
}
