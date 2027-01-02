# [SQLSheet](https://ryoskyz.github.io/sqlsheet/) <img src="src/site/sphinx/_images/logo-no-background.svg" alt="drawing" width="200" align="right"/>

> **Fork notice**: This fork is based on upstream `panchmp/sqlsheet` tag `sqlsheet-7.2` and uses fork versions `v7.2.1-fork.N` (see [Versioning](#versioning) below). See [Quality Dashboard](https://ryoskyz.github.io/sqlsheet/quality/) and [docs/quality-report.md](docs/quality-report.md) for test, coverage, and static analysis results.

> [!WARNING]
> **Data loss & no-warranty disclaimer**
> Write operations (`INSERT`, `UPDATE`, `DELETE`, `CREATE TABLE`, `DROP TABLE`, `ALTER TABLE`, and `writeStreaming=true`) overwrite the target spreadsheet and **may cause unintended data loss, corruption, or loss of formulas, formatting, charts, comments, or metadata**.
> This software is provided **"AS IS" without warranty or guarantee of any kind** (see [LICENSE](LICENSE)). **Always back up original files** before writing, and restrict write usage to **testing or non-critical workflows** where data loss causes no real harm.

## Versioning

- **Format**: `v7.2.1-fork.N` (snapshot builds use `7.2.1-fork.N-SNAPSHOT`).
- **Why bumped from `7.2` to `7.2.1`**: Under SemVer / Maven / Gradle version comparison rules, a pre-release suffix such as `7.2-fork.1` sorts **lower** than `7.2`, making it compare as older than the upstream base. Bumping the patch version by one (`7.2` → `7.2.1`) ensures this fork's modified baseline sorts newer than `7.2`, while `-fork.N` avoids colliding with future upstream releases.

## Changes from Upstream (`sqlsheet-7.2`)

Existing SQL/JDBC behavior from upstream remains compatible; see [CHANGELOG.md](CHANGELOG.md) for release-by-release history. Major additions and hardening in this fork:

### Formats & Virtual Filesystems
- **LibreOffice Calc (`.ods`)**: Full ODF 1.2/1.3 read/write via `OdsCodec` (`jdbc:ods:` and `jdbc:xls:...ods`), including `readStreaming=true` (`OdsRowStream`) and `writeStreaming=true` (`OdsStreamingWriter`), verified with LibreOffice Calc `26.8.1.1`.
- **Read-Only Excel Formats (`.xlsm`, `.xlsb`)**: `.xlsm` and `.xlsb` (via `XlsbCodec` / POI `XSSFBReader`) open strictly read-only across `file:`, `classpath:`, and VFS2 (including `readStreaming=true`). Write/DDL and creating new `.xlsm`/`.xlsb` files are rejected.
- **Apache Commons VFS 2**: Required runtime dependency routing `file:`, `classpath:`, in-memory (`ram:///`, `tmp:///`), and archive (`zip:file:///`, `tar:`, `gz:`, `res:`) URIs directly via `VfsSupport` (no extra `vfs:` prefix). Remote schemes require `allowRemote=true` and caller-supplied client JARs (see [THIRD_PARTY.md](THIRD_PARTY.md)); credentials are redacted from logs/errors.
- **Streaming Mode**: Verified `writeStreaming=true` end-to-end for `.xlsx` (including flushes beyond the 1,000-row `SXSSFWorkbook` window) and fixed `.xls` `readStreaming=true` blank/missing/error cells to return `null` (**0 skipped tests**).

### SQL Capabilities
- **`SELECT`**: Column projection / `AS` aliases (regular and streaming via `ProjectedResultSet`, including literals, `?` parameters, and arithmetic expressions), `FROM`-less constant `SELECT`, `SELECT ... INTO <new_table>` (non-streaming writable `.xls`/`.xlsx`/`.ods`), `SELECT DISTINCT` (non-streaming), `GROUP BY` / `HAVING` (non-streaming), and simple/grouped aggregates (`COUNT(*|expr)`, `SUM`, `AVG`, `MIN`, `MAX`, `STRING_AGG`, `GROUP_CONCAT`, with `DISTINCT` non-streaming only).
- **Scalar & Arithmetic Expressions**: Arithmetic operators (`+`, `-`, `*`, `/`, `%`, unary `-`), `UPPER`, `LOWER`, `TRIM` (`LEADING`/`TRAILING`/`BOTH`, whitespace and custom characters), `LENGTH`, `COALESCE`, `IFNULL`, `NULLIF`, `SUBSTRING`/`SUBSTR`, `LEFT`, `RIGHT`, `LPAD`, `RPAD`, `REPEAT`, `REVERSE`, `INSTR`/`LOCATE`, `CASE WHEN` (searched & simple), `CONCAT`, `CONCAT_WS`, `REPLACE`, `ABS`, `ROUND`, `CEIL`/`CEILING`, `FLOOR`, `MOD`, `POWER`, `SQRT`, `SIGN`, `GREATEST`, `LEAST`, `YEAR`, `MONTH`, `DAY`/`DAYOFMONTH`, `DATEDIFF`, `DATE_ADD`, and `DATE_SUB` across `WHERE`, `SELECT`, `ORDER BY`, `GROUP BY`, `HAVING`, and aggregate expressions.
- For the complete feature-by-feature matrix across regular, `readStreaming=true`, and `writeStreaming=true` modes, see **[docs/sql-jdbc-support.md](docs/sql-jdbc-support.md)**.
- **Filtering, Sorting & Slicing**: Non-destructive `WHERE` (`=`, `!=`/`<>`, `<`〜`>=`, `BETWEEN`, `IS [NOT] NULL`, `IS [NOT] TRUE/FALSE`, `LIKE`/`ILIKE` + `ESCAPE`, `IN`, column comparisons, `AND`/`OR`/`NOT`, `?` params; streaming-capable), `ORDER BY` (multi-key, ordinal positions, `NULLS FIRST/LAST`; non-streaming), and `LIMIT`/`OFFSET` (regular and streaming).
- **DML**: `INSERT` (column-less syntax, multi-row `VALUES`, `INSERT INTO ... SELECT ...`, ANSI `DATE`/`TIME`/`TIMESTAMP` literals, `CURRENT_*`, JDBC batching), `UPDATE`, and `DELETE` (writable non-streaming `.xls`/`.xlsx`/`.ods`, transactional).
- **DDL**: `CREATE TABLE [IF NOT EXISTS]`, `DROP TABLE [IF EXISTS]`, `TRUNCATE TABLE`, and `ALTER TABLE ADD / DROP [IF EXISTS] / RENAME COLUMN / RENAME TO` (writable non-streaming `.xls`/`.xlsx`/`.ods`, transactional).

### JDBC & Transactions
- **Driver SPI & Compatibility**: Registered `com.sqlsheet.XlsDriver` in `META-INF/services/java.sql.Driver` (JDBC 4.0+ auto-discovery); implemented `setMaxRows`/`getMaxRows`, `getUpdateCount`, `getWarnings`/`clearWarnings`, `PreparedStatement.getMetaData()`, `SimpleParameterMetaData`, `setReadOnly(true)` enforcement, and streaming metadata/compat methods.
- **Transactions**: Single-connection `autoCommit` (defaults to `true`), `commit()`, `rollback()`, and `Savepoint` for writable non-streaming `.xls`/`.xlsx`/`.ods`, committing via sibling temp file staging (`fsync` + `ATOMIC_MOVE` on local `file:`; `moveTo` on writable VFS2).
- **Lifecycle & Exception Semantics**: Idempotent `close()`, cascading `Statement.close()`, use-after-close checks, unified 0-sheet workbook lifecycle (non-existent writable targets stay in-memory until save with auto-created parent directories; mutating down to `0` sheets deletes the target on `commit`/`close`, while pre-existing `0`-sheet files opened unmodified remain untouched; `doDropTable` invalidates `sheet2rs` cache), and clear separation between unimplemented features (`SQLFeatureNotSupportedException("Not supported yet.")`) and invalid-mode / read-only conflicts (`SQLException` with `SQLSTATE_INVALID_PARAMETER = "22023"` / `SQLSTATE_READ_ONLY = "25006"`).

### Runtime, Packaging & Security
- **Runtime & Packaging**: Targets **JDK 17** (`--release 17`) with modernized dependencies ([THIRD_PARTY.md](THIRD_PARTY.md)), build-time version metadata (`META-INF/sqlsheet-version.properties`, `Implementation-Version`), and `META-INF/LICENSE` + `META-INF/THIRD_PARTY.md` bundled in `jar`, `sourcesJar`, and `javadocJar`.
- **Security Hardening**: XXE-hardened StAX parsing (`SafeXml`; inline in `XlsxSheetIterator` for FindSecBugs), zip-bomb/duplicate-entry/path-traversal guards (`SafePath`, `OdsCodec`), local URL allowlisting (`file:` / `jar:file:`), `setCharacterStream` 10 MB cap, and Apache POI `ZipSecureFile` default guard tests.

### Quality Gates, CI & Docs
- **Static Analysis & Testing**: `javac -Xlint`, Error Prone, Checkstyle (`scope="package"` Javadoc, `MagicNumber`), PMD 7 (`AvoidDuplicateLiterals`, `PreserveStackTrace`, `CompareObjectsWithEquals`), SpotBugs + FindSecBugs (`effort = MAX`), PMD CPD (`ignoreFailures = false`, **0 blocks**), ArchUnit (`5/5`), JaCoCo gates (`C0 >= 98.0%`, `Line >= 98.0%`), `PITest`, CycloneDX SBOM, and refactoring (**−3,205 net lines** at baseline).
- **Docs & Release Automation**: Gradle `generateQualityDashboard` with SLOC tracking, `package-info.java` across all 9 packages, GitHub Pages landing page (`/`) + dashboard (`/quality/`) + Javadoc (`/javadoc/`), Node.js 24 workflows (Gradle CI, CodeQL, Trivy, Lint), and automated GitHub Release artifacts (`release.yml`).

---

[![Gradle CI](https://github.com/ryoskyz/sqlsheet/actions/workflows/gradle.yml/badge.svg)](https://github.com/ryoskyz/sqlsheet/actions/workflows/gradle.yml)
[![CodeQL](https://github.com/ryoskyz/sqlsheet/actions/workflows/codeql.yml/badge.svg)](https://github.com/ryoskyz/sqlsheet/actions/workflows/codeql.yml)
[![Trivy](https://github.com/ryoskyz/sqlsheet/actions/workflows/trivy.yml/badge.svg)](https://github.com/ryoskyz/sqlsheet/actions/workflows/trivy.yml)
[![Lint](https://github.com/ryoskyz/sqlsheet/actions/workflows/lint.yml/badge.svg)](https://github.com/ryoskyz/sqlsheet/actions/workflows/lint.yml)
[![Release](https://img.shields.io/github/v/release/ryoskyz/sqlsheet)](https://github.com/ryoskyz/sqlsheet/releases)
[![Quality Dashboard](https://img.shields.io/badge/Quality-Dashboard-blue)](https://ryoskyz.github.io/sqlsheet/quality/)
[![Javadoc](https://img.shields.io/badge/Javadoc-GitHub_Pages-blue)](https://ryoskyz.github.io/sqlsheet/javadoc/)
[![License](https://img.shields.io/badge/License-Apache_2.0-blue)](LICENSE)


## Summary

**SQLSheet** is a **JDBC driver for Excel (`.xls`, `.xlsx`, `.xlsm`, `.xlsb`) and LibreOffice Calc (`.ods`) spreadsheets** based on Apache POI, JSQLParser, and Apache Commons VFS 2 with support for:

- `SELECT [DISTINCT] * | col [AS alias] | func(...) | COUNT/SUM/AVG/MIN/MAX(...) FROM` statements (including `WHERE`/`ILIKE`, `ORDER BY`, and `LIMIT`/`OFFSET`)
- `INSERT INTO` statements (including column-less syntax, multi-row `VALUES`, ANSI `DATE`/`TIME`/`TIMESTAMP` literals, `CURRENT_*`, and JDBC batching)
- `UPDATE` and `DELETE FROM` statements (non-streaming writable formats)
- `CREATE TABLE [IF NOT EXISTS]`, `DROP TABLE [IF EXISTS]`, `TRUNCATE TABLE`, and `ALTER TABLE ADD / DROP [IF EXISTS] / RENAME COLUMN / RENAME TO` statements
- Custom Sheet Headers
- Streaming Mode of large data sets
- Database and ResultSet MetaData
- Formula Evaluation

### Supported Formats

| Format | Mode | `readStreaming=true` | `writeStreaming=true` | Notes |
| --- | --- | --- | --- | --- |
| `.xls` | Read / Write | Supported (`XlsRowStream` / `XlsSheetIterator`) | Unsupported | Apache POI `HSSFWorkbook` |
| `.xlsx` | Read / Write | Supported (`StreamingReader`) | Supported (`SXSSFWorkbook`) | Apache POI `XSSFWorkbook` |
| `.ods` | Read / Write | Supported (`OdsRowStream`, StAX) | Supported (`OdsStreamingWriter`, StAX) | `OdsCodec` (ODF 1.2/1.3; both regular & `OdsStreamingWriter` verified with LibreOffice Calc `26.8.1.1`) |
| `.xlsm` | **Read-only** | Supported | Unsupported | Protects macros (`vbaProject.bin`) and signatures |
| `.xlsb` | **Read-only** | Supported (`XlsbRowStream`, `XSSFBReader`) | Unsupported | `XlsbCodec` (event-based POI `XSSFBReader`) |

Non-spreadsheet text formats (CSV / TSV) and template/add-in formats are **out of scope**. Read-only VFS2 sources (`zip:file:`, `tar:`, `gz:`, `res:`, `classpath:`) open strictly read-only.

> **Note on visibility & filters**: Hidden sheets, hidden rows, hidden columns, and AutoFilter states are currently ignored and treated as normal data.

A `Catalog` defines the folder of the spreadsheet files and the `Schema` sets the filename of each file. Every sheet represents a `Table` and its `Fields` are defined by the sheet columns.

The goal is to **extract or insert data** from and into the spreadsheets with SQL statements only. There is **no DB Engine or support for any advanced SQL features** beyond access of simple data frames.
Although it would be very easy to transfer data to a Java In Memory Database like H2, HyperSQL or DuckDB for this purpose.

## License

**SQLSheet** is licensed under the Apache License, Version 2.0 (the "License"). See [THIRD_PARTY.md](THIRD_PARTY.md) for the full third-party dependency and license inventory (including transitive runtime dependencies and development-only tools).

## Prerequisites

Requires **Java (JDK / JRE) `17+`** (compiled with `--release 17`; build with the included Gradle Wrapper `8.10`).

For the complete dependency, version, scope (including required `org.apache.commons:commons-vfs2` and optional unbundled remote protocol client libraries), and license inventory, see **[THIRD_PARTY.md](THIRD_PARTY.md)**. You can regenerate reports locally with `./gradlew generateLicenseReport` and `./gradlew cyclonedxDirectBom`.

## Gradle Usage

This fork is distributed via **[GitHub Releases](https://github.com/ryoskyz/sqlsheet/releases)** (not published to Maven Central):

- **Option A (Recommended — no local build)**: Download `sqlsheet-7.2.1-fork.14.jar` from [Releases](https://github.com/ryoskyz/sqlsheet/releases) and add it to your classpath (or `implementation files(...)`).
- **Option B (Local `mavenLocal()` coordinates)**: Only needed if you want to reference this fork via `implementation 'com.google.code.sqlsheet:sqlsheet:7.2.1-fork.14'` from another local Gradle build:

```bash
./gradlew build
./gradlew publishToMavenLocal
```

```groovy
repositories {
    mavenLocal()
    mavenCentral()
}

dependencies {
    // Local build of this fork (v7.2.1-fork.14)
    implementation 'com.google.code.sqlsheet:sqlsheet:7.2.1-fork.14'
}
```


## Usage example:
 * [Java code example](http://code.google.com/p/sqlsheet/wiki/HowToMaven)
 * [Scriptella driver](http://scriptella.javaforge.com/docs/api/scriptella/driver/xls/package-summary.html#package_description)
 * [driver](https://code.google.com/p/sqlsheet/source/browse/trunk/sqlsheet/src/test/resources/xlsload.xml) in [ unit test](https://code.google.com/p/sqlsheet/source/browse/trunk/sqlsheet/src/test/java/com/googlecode/sqlsheet/XlsDriverIntegrationTest.java)

<details>
<summary><strong>Java (JDBC) example</strong></summary>

```java
Class.forName("com.googlecode.sqlsheet.Driver");

Connection writeConnection = DriverManager.getConnection("jdbc:xls:file:test.xlsx");

Statement writeStatement = writeConnection.createStatement();

writeStatement.executeUpdate("CREATE TABLE TEST_INSERT(COL1 INT, COL2 VARCHAR(255), COL3 DATE)");

PreparedStatement writeStatement2 =
writeConnection.prepareStatement("INSERT INTO TEST_INSERT(COL1, COL2, COL3) VALUES(?,?,?)");

for(int i = 0; i<3;i++){
  writeStatement2.setDouble(1, i);
  writeStatement2.setString(2, "Row" + i);
  writeStatement2.setDate(3, new java.sql.Date(new Date().getTime()));
  writeStatement2.execute();
}

writeStatement.close();
writeStatement2.close();
writeConnection.close();
```

</details>

<details>
<summary><strong>Scriptella ETL example (Write)</strong></summary>

```xml
<!DOCTYPE etl SYSTEM "http://scriptella.javaforge.com/dtd/etl.dtd">
<etl>

  <connection id="xls" url="jdbc:xls:file:extracttest.xls"/>
  <connection id="xlsx" url="jdbc:xls:file:extracttest.xlsx"/>
  <connection id="java" driver="janino"/>

  <script connection-id="xls">
    CREATE TABLE "2009"(
      COL1 INT,
      COL2 VARCHAR(255),
      COL3 DATE
    );
  </script>

  <script connection-id="xlsx">
    CREATE TABLE "2009"(
      COL1 INT,
      COL2 VARCHAR(255),
      COL3 DATE
    );
  </script>

  <query connection-id="java">
    set("COL1", 1);
    set("COL2", "Test");
    set("COL3", new java.util.Date());
    next();
    <script connection-id="xls">
      INSERT INTO "2009" (COL1, COL2, COL3) VALUES(?COL1, ?COL2, ?COL3);
    </script>
    <script connection-id="xlsx">
      INSERT INTO "2009" (COL1, COL2, COL3) VALUES(?COL1, ?COL2, ?COL3);
    </script>
  </query>

</etl>
```

</details>

<details>
<summary><strong>Scriptella ETL example (Read)</strong></summary>

```xml
<!DOCTYPE etl SYSTEM "http://scriptella.javaforge.com/dtd/etl.dtd">
<etl>

  <connection id="xls" url="jdbc:xls:file:extracttest.xls"/>
  <connection id="xlsx" url="jdbc:xls:file:extracttest.xlsx"/>
  <connection id="java" driver="janino"/>

  <query connection-id="xls">
    SELECT * FROM "2009";
    <script connection-id="java">
      System.out.println(((Double)get("COL1")).intValue());
      System.out.println((String)get("COL2"));
      System.out.println((java.util.Date) get("COL3"));
    </script>
  </query>

  <query connection-id="xlsx">
    SELECT * FROM "2009";
    <script connection-id="java">
      System.out.println(((Double)get("COL1")).intValue());
      System.out.println((String)get("COL2"));
      System.out.println((java.util.Date) get("COL3"));
    </script>
  </query>

</etl>
```

</details>

## Logging

SQLSheet logs diagnostics through `org.slf4j:slf4j-api` and does **not** bundle any logging implementation or configuration file. To enable and filter logs (e.g., `INFO` / `WARN` / `DEBUG` for `com.sqlsheet`), add your preferred SLF4J provider (such as `logback-classic`, `log4j-slf4j2-impl`, or `slf4j-simple`) and configuration file to your application.

## Acknowledgements

This fork is based on [panchmp/sqlsheet](https://github.com/panchmp/sqlsheet). To support the upstream project, please refer to the upstream repository.
