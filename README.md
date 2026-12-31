# [SQL Sheet 7 Website](https://manticore-projects.com/sqlsheet) <img src="src/site/sphinx/_images/logo-no-background.svg" alt="drawing" width="200" align="right"/>

> **Fork notice**: This fork is based on upstream `panchmp/sqlsheet` tag `sqlsheet-7.2` and uses fork versions `v7.2.1-fork.N` (see [Versioning](#versioning) below). The badges below originate from upstream. See [docs/quality-report.md](docs/quality-report.md) for unit test, coverage, and static analysis results.

> [!WARNING]
> **Data loss & no-warranty disclaimer**
> Write operations (`INSERT`, `UPDATE`, `DELETE`, `CREATE TABLE`, `DROP TABLE`, `ALTER TABLE`, and `writeStreaming=true`) overwrite the target spreadsheet and **may cause unintended data loss, corruption, or loss of formulas, formatting, charts, comments, or metadata**.
> This software is provided **"AS IS" without warranty or guarantee of any kind** (see [LICENSE](LICENSE)). **Always back up original files** before writing, and restrict write usage to **testing or non-critical workflows** where data loss causes no real harm.

## Versioning

- **Format**: `v7.2.1-fork.N` (snapshot builds use `7.2.1-fork.N-SNAPSHOT`).
- **Why bumped from `7.2` to `7.2.1`**: Under SemVer / Maven / Gradle version comparison rules, a pre-release suffix such as `7.2-fork.1` sorts **lower** than `7.2`, making it compare as older than the upstream base. Bumping the patch version by one (`7.2` → `7.2.1`) ensures this fork's modified baseline sorts newer than `7.2`, while `-fork.N` avoids colliding with future upstream releases.

## Changes from Upstream (`sqlsheet-7.2`)

In this initial baseline, existing SQL/JDBC functionality from upstream is kept compatible. Going forward, this fork is intended for feature extensions (such as LibreOffice Calc `.ods` support) and will diverge from upstream. Differences in this baseline focus on runtime modernization, security hardening, consistency, and quality gates:

- **Java & Dependencies**: Target upgraded to **JDK 17** (`--release 17`); upgraded `org.apache.poi:poi` / `poi-ooxml` (`6.0.1`), `com.github.pjfanning:excel-streaming-reader` (`6.0.0`), `com.github.jsqlparser:jsqlparser` (`5.4`), `commons-io` (`2.22.0`), `org.apache.commons:commons-vfs2` (`2.10.0`), `org.scriptella:scriptella-core` / `scriptella-drivers` (`1.8.0`), `org.codehaus.janino:janino` (`3.1.12`), `junit-jupiter` (`5.14.5`).
- **Build-time Driver Version**: `XlsDriver` version constants are embedded at build time via `META-INF/sqlsheet-version.properties` and JAR `Implementation-Version`.
- **Security Hardening**: XXE-hardened StAX parsing via `SafeXml` (`SUPPORT_DTD=false`, external entities/DTD/schema disabled; kept inline in `XlsxSheetIterator` for FindSecBugs intraprocedural verification), strict URL allowlisting (`file:` / local `jar:file:`) against SSRF, classpath traversal / null-byte rejection, `setCharacterStream` length cap (10 MB), and Apache POI `ZipSecureFile` default guard tests.
- **JDBC Consistency & Close Lifecycle**: Unified unimplemented JDBC methods to `SQLFeatureNotSupportedException("Not supported yet.")`, kept double `close()` idempotent (no-op), added cascading `Statement.close()`, tracked `XlsStreamResultSet.isClosed()`, fixed stale closed `ResultSet` caching in `AbstractXlsStatement`, and threw `SQLException` on use-after-close.
- **Quality & Static Analysis**: Enforced `javac -Xlint`, Google Error Prone (`2.36.0`), Checkstyle (`scope="package"` Javadoc rules), PMD 7, SpotBugs + FindSecBugs (`1.14.0`, SARIF v2.1.0), PMD CPD (**0 duplicate blocks**), ArchUnit (`5/5`), CycloneDX SBOM, Dependency Analysis (`buildHealth`), and GitHub Actions workflows (CodeQL, Trivy, `typos`/`actionlint`/`yamllint`).
- **Coverage & Refactoring**: Extracted shared abstract base classes and default-method interfaces (**−3,205 net lines** vs upstream baseline); JaCoCo gates enforced at C0 `>= 98.0%` and Line `>= 98.0%`.
- **LibreOffice Calc (`.ods`) Support**: Added `OdsCodec` (ODF 1.2/1.3 read/write via `jdbc:ods:` and `jdbc:xls:...ods`) with XXE, zip-bomb, duplicate-entry, and path-traversal (`SafePath`) protections. Both `readStreaming=true` (lazy StAX `OdsRowStream`) and `writeStreaming=true` (disk-backed `OdsStreamingWriter`) are supported.
- **Macro-Enabled Excel (`.xlsm`) Read-Only Support**: Existing `.xlsm` files open strictly read-only (`isReadOnly() == true`, including `readStreaming=true`); write/DDL statements, `writeStreaming=true`, and creating new empty `.xlsm` files are rejected to protect macros and signatures.
- **Excel Binary Workbook (`.xlsb`) Read-Only Support**: Added `com.sqlsheet.xlsb.XlsbCodec` using Apache POI's event-based `XSSFBReader` / `XSSFBSheetHandler` API. `.xlsb` files open strictly read-only across local `file:`, `classpath:`, and VFS2 (including `readStreaming=true` via `XlsbRowStream`); write/DDL, `writeStreaming=true`, and creating new empty `.xlsb` files are rejected.
- **Virtual Filesystems (Apache Commons VFS 2)**: Added direct VFS2 URI support via `com.sqlsheet.vfs.VfsSupport` (`commons-vfs2:2.10.0`) with no extra `vfs:` prefix, e.g. `jdbc:xls:ram:///book.xlsx` or `jdbc:ods:zip:file:///archive.zip!/book.ods` (supports read/write on writable providers, read-only on archives, `readStreaming`/`writeStreaming`, and credential redaction in logs/errors). Local, in-memory, and archive schemes are allowed by default; remote schemes (`http`, `https`, `ftp`, `sftp`, etc.) remain blocked against SSRF unless `allowRemote=true` is explicitly set.
- **Streaming Mode**: Verified `writeStreaming=true` end-to-end for `.xlsx` (including flushes beyond the 1,000-row `SXSSFWorkbook` window) and re-enabled `XlsDriverStreamingTest.testXlsConnectWriteStream` (**0 skipped tests**).
- **Streaming JDBC Compatibility**: Implemented `findColumn`/`wasNull` on `XlsStreamResultSet`, `getResultSetType`/`getResultSetConcurrency`/`getResultSetHoldability` on `XlsStreamStatement`, `DatabaseMetaData.getTables`/`getColumns` and `PreparedStatement.getMetaData()` on `StreamingRowSource` (`.xls`, `.ods`, `.xlsb`), and `isValid`/`getClientInfo`/`setReadOnly` on `AbstractXlsConnection`.
- **JDBC Transactions**: Implemented `getAutoCommit()` (defaults to `true`; pending writes persist on `close()` for batch performance), `setAutoCommit(boolean)`, `commit()`, `rollback()`, and `Savepoint` (`setSavepoint()`, `setSavepoint(String)`, `rollback(Savepoint)`, `releaseSavepoint(Savepoint)`) for writable non-streaming `.xls`, `.xlsx`, and `.ods` connections. Commits stage to a sibling temp file before replacing the target (`fsync` + `ATOMIC_MOVE` for local `file:`; temp `moveTo` for other writable VFS2 providers). Single-connection only (`TRANSACTION_NONE`); unsupported on read-only connections and `writeStreaming=true`.
- **SQL `ORDER BY`**: Added in-memory stable `ORDER BY` sorting (`ASC`/`DESC`, multi-key, 1-based ordinal positions, `NULLS FIRST`/`NULLS LAST`, numeric/date/boolean/string/formula values) without mutating underlying sheets (works on read-only formats too). Explicitly rejected with `SQLFeatureNotSupportedException("Not supported yet.")` on `readStreaming=true`.
- **SQL `WHERE`**: Added non-destructive `WHERE` filtering (`=`, `!=`/`<>`, `<`, `<=`, `>`, `>=`, `BETWEEN`/`NOT BETWEEN`, `IS NULL`/`IS NOT NULL`, `LIKE`/`NOT LIKE`, `ILIKE`/`NOT ILIKE` with optional `ESCAPE`, `IN`/`NOT IN`, column-to-column comparisons, `AND`/`OR`/`NOT`, parentheses, and `PreparedStatement` `?` parameters) composable with `ORDER BY`. Also supported in constant-memory `readStreaming=true` mode across `.xlsx`, `.xlsm`, `.xls`, `.ods`, and `.xlsb` (while `ORDER BY` remains rejected on `readStreaming=true`).
- **ANSI Date/Time Literals & Column-less `INSERT`**: Added `DATE '...'`, `TIME '...'`, `TIMESTAMP '...'` literals, `CURRENT_DATE` / `CURRENT_TIME` / `CURRENT_TIMESTAMP` keywords, and `INSERT INTO <table> VALUES (...)` without an explicit column list (including multi-row, `PreparedStatement` `?` binding, and `.ods` `writeStreaming=true`).
- **Column Projection & `SELECT DISTINCT`**: Added `SELECT col1, col2 [AS alias]` projection across non-streaming and `readStreaming=true` modes (via `ProjectedResultSet`, including `ResultSetMetaData` and `findColumn` label mapping), and `SELECT DISTINCT` on non-streaming connections (composable with projection, `WHERE`, `ORDER BY`, `LIMIT`, `OFFSET`; rejected on `readStreaming=true`). Aggregate functions remain out of scope.
- **SQL `LIMIT` / `OFFSET`**: Added `LIMIT n`, `OFFSET m`, `LIMIT n OFFSET m`, and `LIMIT offset, count` slicing on `SELECT *` (applied after `WHERE` and `ORDER BY`, and supported in `readStreaming=true` mode).
- **DDL `IF (NOT) EXISTS`**: Added `CREATE TABLE IF NOT EXISTS` and `DROP TABLE IF EXISTS` support for writable connections.
- **Multi-Row `INSERT` & Batching**: Added multi-row `INSERT INTO ... VALUES (...), (...)` (including `.ods` `writeStreaming=true` and `PreparedStatement` `?` parameters) and `addBatch()` / `clearBatch()` / `executeBatch()` on `XlsStatement` and `XlsPreparedStatement`.
- **SQL `UPDATE` & `DELETE`**: Added `UPDATE <table> SET ... [WHERE ...]` and `DELETE FROM <table> [WHERE ...]` support for writable non-streaming `.xls`, `.xlsx`, and `.ods` connections (including `PreparedStatement` `?` placeholders, exact affected row counts from `executeUpdate()`, and transactional `commit()`/`rollback()`/`Savepoint`). Rejected on read-only connections and streaming modes.
- **SQL `ALTER TABLE ADD [COLUMN]`**: Added `ALTER TABLE <table> ADD [COLUMN]` (single and multi-column, `IF EXISTS`, case-insensitive duplicate checks, cache invalidation, and transaction rollback support) for writable non-streaming `.xls`, `.xlsx`, and `.ods` sheets. Unsupported operations (`DROP COLUMN`, `ADD PRIMARY KEY`, streaming writes, read-only connections) are rejected.
- **`WHERE` String Functions & Boolean Truth Predicates**: Added `UPPER`, `LOWER`, and `TRIM` (`LEADING`/`TRAILING`/`BOTH`, including nested expressions) and `IS TRUE` / `IS FALSE` / `IS NOT TRUE` / `IS NOT FALSE` (SQL three-valued logic for `NULL`) across regular, streaming, `UPDATE`, and `DELETE` queries. Fixed `.xls` `readStreaming=true` blank/missing/error cell handling to return `null` instead of `""`.
- **JDBC Read-Only & Prepared Metadata**: Enforced `Connection.setReadOnly(true)` on writable `XlsConnection` instances (blocking DDL/DML and `setAutoCommit(false)`, rejecting enabling read-only with uncommitted writes), and implemented non-streaming `XlsPreparedStatement.getMetaData()` (including projected columns and `AS` aliases; `null` for non-`SELECT`).
- **Quality Site, Javadoc & Release Automation**: Separated GitHub Pages into a project landing page (`/`), quality dashboard (`/quality/`), and Javadoc (`/javadoc/`); added Gradle `generateQualityDashboard`, SLOC tracking, `package-info.java` across all 9 packages, tightened static analysis (`cpdCheck.ignoreFailures = false`, SpotBugs `effort = MAX`), Node.js 24 workflows, `THIRD_PARTY.md`, and automatic GitHub Release artifact publishing (JAR, `-sources.jar`, `-javadoc.jar`, SBOM, `THIRD_PARTY.md`, `LICENSE`, `SHA256SUMS.txt`).

---

[![Maven Central](https://maven-badges.herokuapp.com/maven-central/com.google.code.sqlsheet/sqlsheet/badge.svg)](http://maven-badges.herokuapp.com/maven-central/com.google.code.sqlsheet/sqlsheet)
[![Gradle CI](https://github.com/panchmp/sqlsheet/actions/workflows/gradle.yml/badge.svg)](https://github.com/panchmp/sqlsheet/actions/workflows/gradle.yml)
[![Publish Snapshot](https://github.com/panchmp/sqlsheet/actions/workflows/publish.yml/badge.svg)](https://github.com/panchmp/sqlsheet/actions/workflows/maven_deploy.yml)
[![Coverage Status](https://coveralls.io/repos/panchmp/sqlsheet/badge.svg?branch=master)](https://coveralls.io/r/panchmp/sqlsheet?branch=master)
[![Codacy Badge](https://app.codacy.com/project/badge/Grade/f40e9d9550494e53bdcb1523a6a074a9)](https://app.codacy.com/gh/manticore-projects/sqlsheet/dashboard?utm_source=gh&utm_medium=referral&utm_content=&utm_campaign=Badge_grade)
[![Javadocs](https://www.javadoc.io/badge/com.google.code.sqlsheet/sqlsheet/sqlsheet.svg)](https://www.javadoc.io/doc/com.google.code.sqlsheet/sqlsheet)
[![License](https://img.shields.io/badge/License-Apache-blue)](#LICENSE)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://egghead.io/courses/how-to-contribute-to-an-open-source-project-on-github?af=5236ad)


## Summary

**SQLSheet** is a **JDBC driver for Excel (`.xls`, `.xlsx`, `.xlsm`, `.xlsb`) and LibreOffice Calc (`.ods`) spreadsheets** based on Apache POI, JSQLParser, and Apache Commons VFS 2 with support for:

- `SELECT [DISTINCT] * | col [AS alias], ... FROM` statements (including `WHERE`/`ILIKE`, `ORDER BY`, and `LIMIT`/`OFFSET`)
- `INSERT INTO` statements (including column-less syntax, multi-row `VALUES`, ANSI `DATE`/`TIME`/`TIMESTAMP` literals, `CURRENT_*`, and JDBC batching)
- `UPDATE` and `DELETE FROM` statements (non-streaming writable formats)
- `CREATE TABLE [IF NOT EXISTS]` statements
- `DROP TABLE [IF EXISTS]` statements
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

A `Catalog` defines the folder of the spreadsheet files and the `Schema` sets the filename of each file. Every sheet represents a `Table` and its `Fields` are defined by the sheet columns.

The goal is to **extract or insert data** from and into the spreadsheets with SQL statements only. There is **no DB Engine or support for any advanced SQL features** beyond access of simple data frames.
Although it would be very easy to transfer data to a Java In Memory Database like H2, HyperSQL or DuckDB for this purpose.

## License

**SQLSheet** is licensed under the Apache License, Version 2.0 (the "License"). See [THIRD_PARTY.md](THIRD_PARTY.md) for the full third-party dependency and license inventory (including transitive runtime dependencies and development-only tools).

## Prerequisites & Dependencies

### Runtime

| Category | Dependency / Prerequisite | Version | Required / Optional | Role / Notes |
| --- | --- | --- | --- | --- |
| Runtime | Java (JDK / JRE) | `17+` | Required | Compiled with `--release 17` |
| API | `org.apache.poi:poi` | `6.0.1` | Required | Excel `.xls` (`HSSFWorkbook`) and common spreadsheet API |
| API | `org.apache.commons:commons-vfs2` | `2.10.0` | Required | Virtual filesystem abstraction (`file:`, `ram:`, `zip:`, etc.) |
| Implementation | `org.apache.poi:poi-ooxml` | `6.0.1` | Required | Excel `.xlsx` / `.xlsm` / `.xlsb` and `SXSSFWorkbook` streaming |
| Implementation | `com.github.pjfanning:excel-streaming-reader` | `6.0.0` | Required | `readStreaming=true` for `.xlsx` / `.xlsm` |
| Implementation | `com.github.jsqlparser:jsqlparser` | `5.4` | Required | SQL parsing (`SELECT`, `INSERT`, `UPDATE`, `DELETE`, DDL, `WHERE`, `ORDER BY`) |
| Implementation | `commons-io:commons-io` | `2.22.0` | Required | I/O helpers (pinned via constraint) |
| Implementation | `com.hrakaroo:glob` | `0.9.0` | Required | Glob pattern matching for `DatabaseMetaData` |
| Constraint | `org.apache.commons:commons-compress` | `1.28.0` | Required (transitive) | Security pin (`CVE-2024-25710`, `CVE-2024-26308`) |
| Optional Provider | Commons VFS2 optional providers (e.g. HTTP/HTTPS, FTP/FTPS, SFTP) | Caller-chosen | Optional | Add to classpath only when accessing remote VFS2 schemes (`allowRemote=true` required for remote URLs) |
| External Tool | LibreOffice Calc | Caller-chosen | Optional | Not required at runtime; useful for manual `.ods` conversion (e.g. CSV/TSV → `.ods`) and visual verification |

All other transitive runtime libraries (XMLBeans, Commons Codec/Collections4/Lang3/Logging/Math3, Log4j API, SLF4J API, SparseBitSet, CurvesAPI, `poi-ooxml-lite`) are listed in [THIRD_PARTY.md](THIRD_PARTY.md).

### Development, Test & Build

| Category | Dependency / Tool | Version | Required / Optional | Role / Notes |
| --- | --- | --- | --- | --- |
| Build Tool | Gradle (via Wrapper) | `8.10` | Required | Use `./gradlew` (`gradlew.bat` on Windows); JDK 17+ required |
| Test | `org.junit.jupiter:junit-jupiter-api` / `engine` / `params` | `5.14.5` | Required (test) | JUnit 5 test runner and parameterized tests |
| Test | `com.tngtech.archunit:archunit-junit5` | `1.5.1` | Required (test) | Architecture rules (`5/5`) |
| Test | `org.scriptella:scriptella-core` / `scriptella-drivers` | `1.8.0` | Required (test) | Integration tests with Scriptella ETL |
| Test | `org.codehaus.janino:janino` | `3.1.12` | Required (test runtime) | Scriptella Java expression driver in tests |
| Test | `de.vandermeer:asciitable` | `0.3.2` | Required (test) | Formatted table output in tests |
| Static Analysis | `com.google.errorprone:error_prone_core` | `2.36.0` | Required (compile/CI) | Compiler-level checks on `src/main/java` (plugin `4.1.0`) |
| Static Analysis | `com.h3xstream.findsecbugs:findsecbugs-plugin` | `1.14.0` | Required (check/CI) | SpotBugs security rules (plugin `6.5.15`, `effort = MAX`) |
| Quality Plugins | Spotless (`8.12.0`), Checkstyle, PMD, CPD (`3.5` / tool `7.9.0`), JaCoCo, Dependency Analysis (`2.19.0`) | See `build.gradle` | Required (check/CI) | Formatting, style, duplication, coverage (`>= 98.0%`), dependency health |
| SBOM / License | CycloneDX (`3.6.1`), Dependency License Report (`3.1.3`) | See `build.gradle` | Optional (CI / audit) | `./gradlew cyclonedxDirectBom`, `./gradlew generateLicenseReport` |
| Mutation Test | PITest (`info.solidsoft.pitest`) | `1.19.0` | Optional (on-demand) | `./gradlew pitest` |
| Docs / Release | `com.manticore-projects.tools:xml-doclet` | `1.0.5` | Optional (on-demand) | `./gradlew xmldoc` (legacy Sphinx RST export) |
| Release / Ops | `git-changelog-gradle-plugin` (`2.0.0`), `gradle-download-task` (`5.7.0`), `gradle-ssh-plugin` (`2.12.0`) | See `build.gradle` | Optional (on-demand) | Legacy changelog generation and remote upload tasks |

## Gradle Usage

This fork builds with **Gradle** (JDK 17+):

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
    // Local build of this fork (v7.2.1-fork.8)
    implementation 'com.google.code.sqlsheet:sqlsheet:7.2.1-fork.8'
}
```


## Usage example:
 * [Java code example](http://code.google.com/p/sqlsheet/wiki/HowToMaven)
 * [Scriptella driver](http://scriptella.javaforge.com/docs/api/scriptella/driver/xls/package-summary.html#package_description)
 * [driver](https://code.google.com/p/sqlsheet/source/browse/trunk/sqlsheet/src/test/resources/xlsload.xml) in [ unit test](https://code.google.com/p/sqlsheet/source/browse/trunk/sqlsheet/src/test/java/com/googlecode/sqlsheet/XlsDriverIntegrationTest.java)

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

## Acknowledgements

This fork is based on [panchmp/sqlsheet](https://github.com/panchmp/sqlsheet). To support the upstream project, please refer to the upstream repository.
