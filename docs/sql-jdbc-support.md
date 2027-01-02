# SQL / JDBC Support Matrix

Comprehensive support status for SQL statements, clauses, functions, formats, and JDBC APIs in SQLSheet (`v7.2.1-fork.15`).

---

## 1. Format & I/O Matrix

| Format | Read | Write | `readStreaming=true` | `writeStreaming=true` | Implementation / Notes |
| --- | :---: | :---: | :---: | :---: | --- |
| `.xls` | Yes | Yes | Yes (`XlsRowStream` / `XlsSheetIterator`) | No (`SQLFeatureNotSupportedException`) | Apache POI `HSSFWorkbook`; `RKRecord` decoded, `NoteRecord` ignored |
| `.xlsx` | Yes | Yes | Yes (`StreamingReader`) | Yes (`SXSSFWorkbook`) | Apache POI `XSSFWorkbook` / `SXSSFWorkbook` |
| `.ods` | Yes | Yes | Yes (`OdsRowStream`, StAX) | Yes (`OdsStreamingWriter`, StAX) | `OdsCodec` (ODF 1.2/1.3; verified with LibreOffice Calc `26.8.1.1`) |
| `.xlsm` | Yes | **No** (Read-only) | Yes | No (`SQLException` `25006`) | Protects macros (`vbaProject.bin`) and signatures |
| `.xlsb` | Yes | **No** (Read-only) | Yes (`XlsbRowStream`, `XSSFBReader`) | No (`SQLException` `25006`) | Read-only binary workbook |
| CSV / TSV | No | No | No | No | Out of scope |

### VFS2 Sources

| Scheme / Source | Read | Write | Notes |
| --- | :---: | :---: | --- |
| `file:` | Yes | Yes (writable formats) | Sibling temp file staging + `fsync` + `ATOMIC_MOVE`; auto-creates parent dirs on save |
| `ram:///`, `tmp:///` | Yes | Yes (writable formats) | In-memory VFS2 targets |
| `classpath:`, `res:` | Yes | No (Read-only) | Strictly read-only |
| `zip:file:///`, `tar:`, `gz:` | Yes | No (Read-only) | Strictly read-only archive sources |
| Remote (`http:`, `https:`, `ftp:`, `sftp:`, etc.) | Opt-in (`allowRemote=true`) | Varies | Requires caller-supplied client JARs (see [THIRD_PARTY.md](../THIRD_PARTY.md)); credentials redacted |

> **Visibility & Filters**: Hidden sheets, hidden rows, hidden columns, and AutoFilter states are currently ignored and treated as normal data.  
> **0-Sheet Lifecycle**: Non-existent writable targets stay in-memory until saved with `>= 1` sheet; mutating down to `0` sheets deletes the target on `commit()`/`close()`; pre-existing `0`-sheet files opened unmodified remain untouched.

---

## 2. SQL Statements & Clauses

> **`Regular (Read-Only)`** covers `.xlsm`, `.xlsb`, read-only VFS2 sources (`classpath:`, `res:`, `zip:`, `tar:`, `gz:`), and `Connection.setReadOnly(true)`.

| Feature | Regular (Writable) | Regular (Read-Only) | `readStreaming=true` | `writeStreaming=true` | Notes |
| --- | :---: | :---: | :---: | :---: | --- |
| `SELECT *` | Yes | Yes | Yes | No (`22023`) | Single table per query |
| `SELECT col [AS alias]` | Yes | Yes | Yes (`ProjectedResultSet`) | No (`22023`) | Projection, expressions, aliases |
| `SELECT` literals / `?` / arithmetic | Yes | Yes | Yes | No (`22023`) | Constants, bound params, `+ - * / %`, unary `-` |
| `FROM`-less `SELECT` (`SELECT 1 + 2`) | Yes | Yes | Yes | No | Rejects `*`, column refs, `WHERE`, `GROUP BY`, `HAVING`, `INTO`, aggregates |
| `SELECT DISTINCT` | Yes | Yes | No (`Not supported yet.`) | No | `DISTINCT ON` is not supported |
| `SELECT ... INTO <new_table>` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Creates new sheet in same workbook; rejects collisions; transactional |
| `WHERE` | Yes | Yes | Yes | No | `=`, `!=`/`<>`, `<`–`>=`, `BETWEEN`, `IS [NOT] NULL`, `IS [NOT] TRUE/FALSE`, `LIKE`/`ILIKE` + `ESCAPE`, `IN`, col comparisons, `AND`/`OR`/`NOT`, `?` |
| `GROUP BY <col\|expr>` | Yes | Yes | No (`Not supported yet.`) | No | Supports scalar expressions (`YEAR(DT)` etc.); `NULL` grouped together |
| `HAVING <predicate>` | Yes | Yes | No (`Not supported yet.`) | No | Works with or without `GROUP BY`; supports aggregate & logical predicates |
| `ORDER BY` | Yes | Yes | No (`Not supported yet.`) | No | Multi-key, ordinal positions, expressions, `NULLS FIRST/LAST` |
| `LIMIT` / `OFFSET` | Yes | Yes | Yes | No | Non-negative integer literals |
| `INSERT INTO ... VALUES (...)` | Yes | No (`25006`) | No (`25006`) | Yes (`.xlsx`/`.ods`) | Column-less syntax, multi-row `VALUES`, ANSI date/time literals, `CURRENT_*`, batching |
| `INSERT INTO ... SELECT ...` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Column-list/column-less, reordered columns, safe self-insert snapshot |
| `UPDATE` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | No `FROM`/`JOIN`; transactional |
| `DELETE FROM` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | No `JOIN`; transactional |
| `TRUNCATE TABLE` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Preserves header row; no `CASCADE`; transactional |
| `CREATE TABLE [IF NOT EXISTS]` | Yes | No (`25006`) | No (`25006`) | Yes (`.xlsx`/`.ods`) | Auto-creates parent dirs on save |
| `CREATE TABLE [IF NOT EXISTS] AS SELECT` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Reuses `SELECT ... INTO` execution path |
| `DROP TABLE [IF EXISTS]` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Invalidates `sheet2rs` cache; deletes file if last sheet removed on mutation |
| `ALTER TABLE ADD [COLUMN] [IF NOT EXISTS]` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Appends columns; per-column `IF NOT EXISTS`; transactional |
| `ALTER TABLE DROP [COLUMN] [IF EXISTS]` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Shifts remaining cells left; transactional |
| `ALTER TABLE RENAME COLUMN <old> TO <new>` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | Case-only rename allowed; rejects collisions |
| `ALTER TABLE [IF EXISTS] <old> RENAME TO <new>` | Yes | No (`25006`) | No (`25006`) | No (`22023`) | 31-char limit; case-insensitive collision check; transactional |
| `JOIN` / Subqueries / `UNION` / `DISTINCT ON` | No | No | No | No | Outside project scope (simple dataframe access) |

---

## 3. Aggregate Functions

| Function | Regular | `readStreaming=true` | `DISTINCT` (Regular) | `DISTINCT` (Streaming) |
| --- | :---: | :---: | :---: | :---: |
| `COUNT(*)` / `COUNT(expr)` | Yes | Yes (constant memory) | Yes (`COUNT(DISTINCT expr)`) | No (`Not supported yet.`) |
| `SUM(expr)` | Yes | Yes (constant memory) | Yes | No (`Not supported yet.`) |
| `AVG(expr)` | Yes | Yes (constant memory) | Yes | No (`Not supported yet.`) |
| `MIN(expr)` / `MAX(expr)` | Yes | Yes (constant memory) | Yes | No (`Not supported yet.`) |
| `STRING_AGG(expr, sep)` | Yes | Yes | Yes | No (`Not supported yet.`) |
| `GROUP_CONCAT(expr[, sep])` | Yes | Yes | Yes | No (`Not supported yet.`) |

---

## 4. Scalar & Expression Functions

All functions below work in `WHERE`, `SELECT`, `ORDER BY`, `GROUP BY`, `HAVING`, aggregate expressions, and `readStreaming=true`:

| Category | Supported Functions / Operators |
| --- | --- |
| **Arithmetic** | `+`, `-`, `*`, `/`, `%`, unary `-` (`BigDecimal`-backed, `null`-propagating, error on division/modulo by zero) |
| **String** | `UPPER`, `LOWER`, `TRIM` (`LEADING`/`TRAILING`/`BOTH`, whitespace & custom chars), `LENGTH`/`CHAR_LENGTH`, `SUBSTRING`/`SUBSTR` (1-based), `LEFT`, `RIGHT`, `LPAD`, `RPAD`, `REPEAT` (capped at `1_048_576`), `REVERSE`, `CONCAT`, `CONCAT_WS`, `REPLACE`, `INSTR`, `LOCATE`, `POSITION(... IN ...)`, `SPLIT_PART` (1-based) |
| **Numeric / Comparison** | `ABS`, `ROUND(x[, scale])`, `CEIL`/`CEILING`, `FLOOR`, `MOD`, `POWER`, `SQRT` (non-negative), `SIGN`, `GREATEST`, `LEAST` |
| **Date / Time** | `CURRENT_DATE`, `CURRENT_TIME`, `CURRENT_TIMESTAMP`, ANSI `DATE`/`TIME`/`TIMESTAMP` literals, `YEAR`, `MONTH`, `DAY`/`DAYOFMONTH`, `EXTRACT(YEAR\|MONTH\|DAY FROM ...)`, `DATE_FORMAT`, `DATEDIFF`, `DATE_ADD`, `DATE_SUB` |
| **Type Conversion / Conditional / Null** | `CAST(expr AS <type>)` (`VARCHAR`/`CHAR`/`TEXT`/`DOUBLE`/`FLOAT`/`INTEGER`/`INT`/`BIGINT`/`LONG`/`DECIMAL`/`NUMERIC`/`DATE`/`BOOLEAN`), `CASE WHEN` (searched & simple), `COALESCE`, `IFNULL`, `NULLIF` |

---

## 5. JDBC API & Transaction Support

| Area | Status | Notes |
| --- | :---: | --- |
| **Driver SPI (`ServiceLoader`)** | Yes | Registered in `META-INF/services/java.sql.Driver` (`com.sqlsheet.XlsDriver`) |
| **Connection `autoCommit` / `commit` / `rollback`** | Yes | Single-connection transactions for writable non-streaming `.xls`/`.xlsx`/`.ods` |
| **`Savepoint`** | Yes | Named & unnamed savepoints (`autoCommit=false`) |
| **`Connection.setReadOnly(true)`** | Yes | Enforced on writes/DDL (`SQLSTATE_READ_ONLY = "25006"`) |
| **`Statement.setMaxRows` / `getMaxRows`** | Yes | Applied to regular and streaming queries |
| **`Statement.getUpdateCount`** | Yes | Updated across DML/DDL/`SELECT INTO`/`INSERT ... SELECT` |
| **`Statement.getWarnings` / `clearWarnings`** | Yes | Supported |
| **`Statement.addBatch` / `executeBatch` / `clearBatch`** | Yes | Supported for `Statement` and `PreparedStatement` |
| **`PreparedStatement.getMetaData()`** | Yes | Supported |
| **`ParameterMetaData`** | Yes | `SimpleParameterMetaData` (ignores `?` inside strings/comments) |
| **`DatabaseMetaData`** | Partial | `getTables`, `getColumns`, `getSchemas`, etc. supported; catalog/index/FK stubs throw `SQLFeatureNotSupportedException` |
| **`ResultSet` (scrollable)** | Yes (regular / grouped) | `XlsResultSet`, `GroupedAggregateResultSet`, `SingleRowAggregateResultSet` |
| **Exception Semantics** | Unified | `SQLFeatureNotSupportedException("Not supported yet.")` for unimplemented features; `SQLException` (`22023` / `25006`) for invalid-mode / read-only conflicts |
| **`close()` Lifecycle** | Yes | Idempotent `close()`, cascading `Statement.close()`, use-after-close checks |
| **`getGeneratedKeys` / `setQueryTimeout` execution / `CallableStatement`** | No | Not supported (`SQLFeatureNotSupportedException`) |
