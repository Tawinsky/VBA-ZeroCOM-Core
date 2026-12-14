# Demos & Reproducible Benchmarks (`VBA-ZeroCOM-Core`)

Standalone, zero-binary `.bas` modules demonstrating empirical performance benchmarks (`QueryPerformanceCounter` microsecond resolution) and real-world public data pipelines across **32-bit and 64-bit Excel (VBA7+)**.

---

## Design Principles

1. **100% Standalone Selection:** Every module in `demos/` is self-contained (no shared helper module required). Import only the core module(s) from `src/` that match the benchmark or workflow you want to evaluate.
2. **In-Place Worksheet Reporting:** Each macro creates (or refreshes) a dedicated, formatted report worksheet directly inside `ActiveWorkbook` (automatically creating a new workbook only if none is open).
3. **7-Bit ASCII VBE Source (`ChrW$`):** Because the VBA IDE imports `.bas` files using the local Windows ANSI codepage, all source files are strictly 7-bit ASCII and build non-ASCII Unicode test strings (CJK, Greek, accented Latin) at runtime via `ChrW$`.
4. **Corporate GPO / Offline Resilience:** Legacy COM baselines (`Scripting.Dictionary`, `ADODB.Stream`) degrade gracefully if blocked by endpoint security (`Err 429`), and network demos automatically synthesize deterministic offline payloads if internet access is unavailable.

---

## Module Matrix & Required Imports

| Demo / Benchmark Module | Macro Entry Point (`Alt+F8`) | Required `src/` Imports | Output Sheet Name | Focus |
| :--- | :--- | :--- | :--- | :--- |
| [`Bench_01_HashEngine.bas`](Bench_01_HashEngine.bas) | `Run_Bench01_HashEngine` | `dictHandler.cls` | `Bench_01_HashEngine` | `dictHandler v1.1.1` vs. `Scripting.Dictionary` (late-bound) vs. `VBA.Collection` across insert, 50/50 hit-miss lookup, upsert, 40% tombstone churn, and teardown ($N = 50,000$). |
| [`Bench_02_GridVsMemoryETL.bas`](Bench_02_GridVsMemoryETL.bas) | `Run_Bench02_GridVsMemoryETL` | `dictHandler.cls` | `Bench_02_GridVsRAM` | Cell-by-cell `Range.Cells` + `.Find` ($2,500$ rows, extrapolated to $100\text{k}$) vs. 2D `Variant()` in RAM with `Scripting.Dictionary` and `dictHandler.TryGet` ($100,000$ rows + checksum parity). |
| [`Bench_03_UnicodeStreamIO.bas`](Bench_03_UnicodeStreamIO.bas) | `Run_Bench03_UnicodeStreamIO` | `FileHandler.bas` | `Bench_03_UnicodeIO` | `FileHandler v2.4.3` Win32 UTF-8 read/write ($50,000$-row CSV) vs. `ADODB.Stream`, non-ANSI CJK/Greek filename resilience vs. `VBA.Open`, and concurrent write-lock sharing (`&H7`). |
| [`Demo_01_PublicMacroETL.bas`](Demo_01_PublicMacroETL.bas) | `Run_Demo01_PublicMacroETL` | `dictHandler.cls`, `FileHandler.bas`, `NetHandler.bas` | `Demo_01_ECB_EuroFX` | Live European Central Bank (ECB) 90-day EuroFX XML ingestion (`eurofxref-hist-90d.xml`, parsed in pure VBA without `MSXML2`) $\rightarrow$ UTF-8 cache $\rightarrow$ $50,000$-order `EUR` normalization + full $350,000$-cell `.Value2` ledger dump. |
| [`Demo_02_RestAndMultipart.bas`](Demo_02_RestAndMultipart.bas) | `Run_Demo02_RestAndMultipart` | `dictHandler.cls`, `FileHandler.bas`, `NetHandler.bas` | `Demo_02_RestMultipart` | Authenticated REST `GET`/`POST` (`URLEncodeUTF8` LUT + custom headers) + binary-safe RFC 7578 `multipart/form-data` upload to `postman-echo.com` + physical `SecureWipeString` RAM scrubbing. |

---

## How to Run Any Demo or Benchmark

1. Open Excel and launch the Visual Basic Editor (`Alt+F11`).
2. Right-click your workbook project $\rightarrow$ **`Import File...`** and import the required module(s) from `src/` (see table above).
3. Right-click $\rightarrow$ **`Import File...`** and import the chosen `.bas` file from `demos/`.
4. Return to Excel, press **`Alt+F8`**, select **`Run_...`**, and click **Run**.

> **Important:** Always use **`File -> Import File...`** so VBE preserves `Attribute VB_Name` and `dictHandler`'s default `Item` member (`Attribute Item.VB_UserMemId = 0`).