# Quality Report (`v7.2.1-fork.7`)

- **Base**: upstream `panchmp/sqlsheet` (`sqlsheet-7.2`)
- **Branch / Commit**: `main` (`v7.2.1-fork.7`)
- **Date**: 2026-12-31
- **Java Target**: JDK 17 (Eclipse Temurin; verified locally on OpenJDK 19.0.2 with `--release 17`)
- **Build Tool**: Gradle 8.10

---

## 1. Summary

| Category | Result | Notes |
| --- | --- | --- |
| **Unit Tests** | **328 total** / 328 passed / 0 failed / 0 errors / **0 skipped** | Includes ANSI `DATE`/`TIME`/`TIMESTAMP` literals, `CURRENT_*`, `ILIKE`, column-less `INSERT`, `SELECT col [AS alias]` projection, `SELECT DISTINCT`, `CREATE IF NOT EXISTS`/`DROP IF EXISTS`, multi-row `INSERT` & batching, `LIMIT`/`OFFSET`, `BETWEEN`/`LIKE ESCAPE`/column comparisons, streaming `WHERE`/`LIMIT`/`OFFSET` across all 5 formats, JDBC compat, `ORDER BY`, `UPDATE`, `DELETE`, VFS2, `.xlsm`, `.xlsb`, transactions, and `Savepoint` |
| **JaCoCo C0 (Instruction)** | **98.21%** (`21,833 / 22,232`, missed `399`) | Gate: `>= 98.0%` (passed) |
| **JaCoCo Line** | **98.09%** (`5,189 / 5,290`, missed `101`) | Gate: `>= 98.0%` ratio (passed) |
| **JaCoCo C1 (Branch)** | **92.08%** (`2,338 / 2,539`, missed `201`) | Across 71 classes |
| **JaCoCo Method / Class** | **99.65%** (`1,423 / 1,428`) / **100.00%** (`71 / 71`) | Zero missed classes |
| **Compiler (`javac -Xlint` + Error Prone `2.36.0`)** | **0 warnings** | Reduced from 655; 6 documented `@SuppressWarnings` (see §5) |
| **Checkstyle (`main` / `test`)** | **0 violations** | `main` enforces `JavadocVariable`, `MissingJavadocType`, `MissingJavadocMethod` (`scope="package"`) |
| **PMD (`main`, PMD 7 ruleset)** | **0 violations** | 10 deprecated PMD 6 rules migrated; 0 deprecation notices |
| **SpotBugs + FindSecBugs `1.14.0`** | **0 findings** | Outputs HTML + SARIF v2.1.0 + XML; `XlsxSheetIterator` StAX config kept inline for intraprocedural XXE checks |
| **Javadoc (`-Xdoclint:all,-missing`)** | **0 errors / 0 warnings** | 2 malformed nested `<a>` tags fixed |
| **ArchUnit (`ArchitectureTest`)** | **5 / 5 passed** | Package isolation, `@Deprecated` checks, no stdout/stderr |
| **Dependency Analysis (`buildHealth`)** | **0 violations** | 3 runtime/wrapper test deps + 1 transitive documented (see §5) |
| **Unimplemented JDBC Exceptions** | **Unified (`0` legacy remaining)** | All use `SQLFeatureNotSupportedException("Not supported yet.")` via `XlsDriver.notSupported()` |
| **PMD CPD (`minimumTokenCount = 50`)** | **0 duplicate blocks** | Down from **42 → 23 → 0 (−100%, −3,205 net lines)** via abstract base classes & default-method mixins |
| **PITest Mutation Testing** | **87% killed / 88% test strength** | Last measured at `v7.2.1-fork.6` (pre `#45`–`#49`): **2,523 / 2,901 killed**, Line **4,876 / 4,983 (98%)**, **No coverage 18** |
| **LibreOffice Calc Interop (`OdsStreamingWriter`)** | **PASS (`26.8.1.1`)** | 1,050-row multi-sheet `.ods` (`& < > " '`, UTF-8 Japanese, booleans, dates, negative decimals, `0`, `NULL`) converted cleanly to `.xlsx` and round-tripped `.ods` with 100% fidelity |
| **Step Count (SLOC, Production Runtime)** | **11,442 code lines** (`14,748` total, `54` files) | Main Java `11,442` (`54` files incl. 3 `package-info.java`) + Runtime Config/Scripts `0` (`0` files). Reference: Build/CI/Quality/Ops `2,284` (`21` files), Test Java `9,695` (`51` files). See §7 |
| **SBOM & Licenses (runtimeClasspath)** | **17 components** | All Apache 2.0 / MIT / BSD (no copyleft) |

---

## 2. Static & Dynamic Analysis Tool Matrix

### Local Gradle Checks (verified)

| Tool | Version | Purpose | Status |
| --- | --- | --- | --- |
| `javac -Xlint` | JDK (`--release 17`) | `rawtypes`, `unchecked`, `deprecation`, `all` compiler checks | 0 warnings |
| Google Error Prone | `2.36.0` | Bug patterns, Javadoc tags, API misuse, `@Override` checks | 0 warnings |
| Checkstyle | Gradle built-in | Code style on `main` and `test` | 0 violations |
| PMD | PMD 7 ruleset | Code quality & complexity rules | 0 violations |
| SpotBugs + FindSecBugs | `6.5.15` / `1.14.0` | Bytecode bugs & security (XXE, SSRF, path traversal, etc.) | 0 findings |
| Javadoc `-Xdoclint` | `all,-missing` | HTML, syntax, reference validation | 0 errors/warnings |
| ArchUnit | `1.5.1` | Package layering & coding rules (`ArchitectureTest`) | 5 / 5 passed |
| JaCoCo | Gradle built-in | C0 / Line / C1 coverage & verification gates | Passed |
| Dependency Analysis | `2.19.0` | Unused / undeclared / `api` vs `implementation` checks | 0 violations |
| CycloneDX SBOM | `3.6.1` (spec 1.6) | Software Bill of Materials (`bom.json` / `bom.xml`) | Generated (17 deps) |
| License Report | `3.1.3` | Runtime dependency license inventory | Generated (17 deps) |
| PMD CPD | `7.9.0` | Copy-paste / duplicate code detection | **0 blocks** (down from 42) |
| PITest | `1.19.0` / JUnit5 `1.2.3` | Mutation testing (`./gradlew pitest`, on demand) | **87% killed / 88% test strength** (`2,523 / 2,901`) |

### Report Output Layout (Human vs CI Integration)

| Purpose | Directory / Artifact | Formats & Tools |
| --- | --- | --- |
| **Human-readable** (`html-reports`) | `build/reports/` (`jacoco/`, `spotbugs/`, `pmd/`, `checkstyle/`, `cpd/`, `tests/test/`) | SpotBugs HTML, PMD HTML, Checkstyle HTML (`main`/`test`), JaCoCo HTML, CPD text, JUnit HTML |
| **Human-readable** (`html-reports`) | `build/reports/dependency-license/*.html` | License Inventory HTML |
| **CI / Integration** (`ci-reports`) | `build/reports/ci/` | SpotBugs **SARIF v2.1.0** & XML, PMD XML, Checkstyle XML (`main`/`test`), JaCoCo XML & CSV, CPD XML, CycloneDX JSON & XML |
| **CI / Integration** (`ci-reports`) | `build/test-results/test/`, `build/reports/dependency-license/*.json` | JUnit XML, License Report JSON |
| **GitHub Security tab** | Code Scanning SARIF upload | CodeQL SARIF, SpotBugs SARIF (`spotbugs.sarif`), Trivy FS & SBOM SARIF |

> **Note**: Gradle 8.10's built-in PMD plugin does not natively emit SARIF (added in Gradle 9.4+), so PMD outputs XML locally alongside HTML.

### GitHub Actions / Repository Config (runs on push to `main` / `master` or PR)

| Workflow / File | Tool | Purpose |
| --- | --- | --- |
| `.github/workflows/gradle.yml` | Gradle CI (JDK 17) | `check`, `jacocoTestCoverageVerification`, `cyclonedxDirectBom` |
| `.github/workflows/codeql.yml` | GitHub CodeQL (`v4`) | Interprocedural taint & vulnerability analysis (`java-kotlin`) |
| `.github/workflows/trivy.yml` | Trivy (`v0.36.0`) | `vuln,secret,misconfig` filesystem scan + CycloneDX SBOM scan (`HIGH,CRITICAL`) |
| `.github/workflows/lint.yml` | `typos` / `actionlint` / `yamllint` | Spell check, Actions workflow lint, YAML lint |
| `.github/dependabot.yml` | Dependabot | Weekly updates for `gradle`, `github-actions` |
| `.github/workflows/publish.yml` | Snapshot publish (JDK 17) | Maven snapshot publication |

> **Note**: Workflows above have not been executed on GitHub Actions yet; verify results after the first push.  
> **Excluded by policy**: SonarQube/SonarCloud (server/token required), OWASP Dependency-Check (`NVD_API_KEY` required; covered by Trivy), gitleaks-action (org license key; covered by Trivy secret scan).  
> **Spotless**: Configured with `ratchetFrom 'origin/master'`; cannot run locally until `origin/master` exists.

---

## 3. JaCoCo Coverage by Class

| Class | C0 Instruction | Line | C1 Branch |
| --- | --- | --- | --- |
| `com.googlecode.sqlsheet.Driver` | 100.0% (3/3) | 100.0% (1/1) | N/A |
| `com.sqlsheet.AbstractXlsConnection` | 100.0% (170/170) | 100.0% (61/61) | 100.0% (4/4) |
| `com.sqlsheet.AbstractXlsDatabaseMetaData` | 99.9% (2,309/2,312) | 100.0% (329/329) | 91.4% (53/58) |
| `com.sqlsheet.AbstractXlsResultSet` | 99.1% (314/317) | 98.5% (66/67) | 89.3% (25/28) |
| `com.sqlsheet.AbstractXlsResultSetMetaData` | 100.0% (321/321) | 100.0% (84/84) | 100.0% (34/34) |
| `com.sqlsheet.AbstractXlsStatement` | 100.0% (73/73) | 100.0% (23/23) | 100.0% (6/6) |
| `com.sqlsheet.ResultSetImpl` | 100.0% (1,415/1,415) | 100.0% (344/344) | 98.3% (116/118) |
| `com.sqlsheet.UnsupportedPreparedStatement` | 100.0% (250/250) | 100.0% (93/93) | 100.0% (14/14) |
| `com.sqlsheet.UnsupportedResultSet` | 100.0% (234/234) | 100.0% (117/117) | N/A |
| `com.sqlsheet.UnsupportedStatement` | 100.0% (65/65) | 100.0% (33/33) | N/A |
| `com.sqlsheet.XlsConnection` | 99.2% (120/121) | 100.0% (33/33) | 83.3% (10/12) |
| `com.sqlsheet.XlsDatabaseMetaData` | 100.0% (81/81) | 100.0% (18/18) | 100.0% (8/8) |
| `com.sqlsheet.XlsDriver` | 93.1% (744/799) | 94.4% (185/196) | 89.8% (106/118) |
| `com.sqlsheet.XlsPreparedStatement` | 97.1% (165/170) | 97.6% (41/42) | 88.9% (16/18) |
| `com.sqlsheet.XlsPreparedStatement$1` | 100.0% (23/23) | 100.0% (4/4) | N/A |
| `com.sqlsheet.XlsResultSet` | 96.2% (1,029/1,070) | 95.0% (249/262) | 87.3% (117/134) |
| `com.sqlsheet.XlsResultSetMetaData` | 100.0% (75/75) | 100.0% (15/15) | 100.0% (8/8) |
| `com.sqlsheet.XlsStatement` | 96.6% (367/380) | 96.7% (88/91) | 88.1% (37/42) |
| `com.sqlsheet.parser.JdbcParameter` | 100.0% (5/5) | 100.0% (1/1) | N/A |
| `com.sqlsheet.parser.SqlSheetParser` (+4 anon) | 100.0% (482/482) | 100.0% (102/102) | 96.3% (52/54) |
| `com.sqlsheet.stream.AbstractXlsSheetIterator` | 100.0% (239/239) | 100.0% (55/55) | 87.5% (14/16) |
| `com.sqlsheet.stream.AbstractXlsSheetIterator$CellValueHolder` | 100.0% (35/35) | 100.0% (9/9) | 100.0% (6/6) |
| `com.sqlsheet.stream.XlsSheetIterator` (+inner) | 92.7% (480/518) | 92.9% (145/156) | 92.1% (58/63) |
| `com.sqlsheet.stream.XlsStreamConnection` | 100.0% (95/95) | 100.0% (33/33) | 83.3% (5/6) |
| `com.sqlsheet.stream.XlsStreamDatabaseMetaData` | 100.0% (76/76) | 100.0% (16/16) | 90.0% (9/10) |
| `com.sqlsheet.stream.XlsStreamingResultSetMetaData` | 94.5% (86/91) | 94.4% (17/18) | 87.5% (14/16) |
| `com.sqlsheet.stream.XlsStreamPreparedStatement` | 95.2% (99/104) | 96.7% (29/30) | 80.0% (8/10) |
| `com.sqlsheet.stream.XlsStreamResultSet` | 98.8% (425/430) | 100.0% (102/102) | 90.0% (45/50) |
| `com.sqlsheet.stream.XlsStreamStatement` | 100.0% (102/102) | 100.0% (30/30) | 75.0% (6/8) |
| `com.sqlsheet.stream.XlsxSheetIterator` | 93.4% (241/258) | 93.3% (70/75) | 90.3% (28/31) |
| `com.sqlsheet.stream.XlsxSheetIterator$XssfDataType` | 100.0% (39/39) | 100.0% (7/7) | N/A |
| `com.sqlsheet.stream.XlsxSheetIterator$XSSFSheetEventHandler` | 95.6% (476/498) | 97.4% (113/116) | 84.1% (58/69) |
| `com.sqlsheet.util.SafeXml` | 100.0% (38/38) | 100.0% (13/13) | 50.0% (1/2) |
| `net.pcal.sqlsheet.XlsDriver` | 100.0% (3/3) | 100.0% (1/1) | N/A |
| **Total** | **98.04% (10,679/10,892)** | **98.06% (2,523/2,573)** | **90.99% (858/943)** |

---

## 4. Unit Test Results (36 Test Classes)

| Test Class | Tests | Failed | Errors | Skipped | Time |
| --- | ---: | ---: | ---: | ---: | ---: |
| `ArchitectureTest` | 5 | 0 | 0 | 0 | 0.233s |
| `Bug8Test` | 1 | 0 | 0 | 0 | 1.229s |
| `Bug9Test` | 2 | 0 | 0 | 0 | 0.283s |
| `CloseLifecycleTest` | 3 | 0 | 0 | 0 | — |
| `CreateTableTest` | 2 | 0 | 0 | 0 | 0.285s |
| `DataTypeTest` | 1 | 0 | 0 | 0 | 0.028s |
| `DeepCoverageTest` | 2 | 0 | 0 | 0 | 0.107s |
| `DriverTest` | 9 | 0 | 0 | 0 | 0.728s |
| `DubbleHeaderNameTest` | 1 | 0 | 0 | 0 | 0.024s |
| `ExhaustiveBranchCoverageTest` | 4 | 0 | 0 | 0 | 0.545s |
| `FullDriverAndStreamIteratorCoverageTest` | 4 | 0 | 0 | 0 | 0.270s |
| `FullJdbcStubsAndBranchesTest` | 3 | 0 | 0 | 0 | 0.231s |
| `FullMetaDataCoverageTest` | 1 | 0 | 0 | 0 | 0.147s |
| `HeadLineFirstColTest` | 1 | 0 | 0 | 0 | 0.047s |
| `HeadLineTest` | 1 | 0 | 0 | 0 | 0.017s |
| `Issue13_NPEOnEmptyCells` | 2 | 0 | 0 | 0 | 0.151s |
| `MutationKillingTest` | 4 | 0 | 0 | 0 | — |
| `ods.OdsCodecTest` | 7 | 0 | 0 | 0 | — |
| `NearHundredCoverageTest` | 3 | 0 | 0 | 0 | 0.126s |
| `parser.SqlSheetParserTest` | 2 | 0 | 0 | 0 | 0.029s |
| `PushToHundredTest` | 2 | 0 | 0 | 0 | 0.143s |
| `ResultSetImplTest` | 1 | 0 | 0 | 0 | 0.007s |
| `SecurityHardeningTest` | 8 | 0 | 0 | 0 | — |
| `SheetAccessTest` | 2 | 0 | 0 | 0 | 0.027s |
| `stream.StreamDeepCoverageTest` | 3 | 0 | 0 | 0 | 0.083s |
| `stream.StreamNearHundredCoverageTest` | 3 | 0 | 0 | 0 | 0.101s |
| `stream.StreamPushToHundredTest` | 3 | 0 | 0 | 0 | 0.074s |
| `stream.XlsSheetIteratorTest` | 3 | 0 | 0 | 0 | 2.439s |
| `stream.XlsStreamCoverageTest` | 3 | 0 | 0 | 0 | 0.117s |
| `stream.XlsxSheetIteratorTest` | 3 | 0 | 0 | 0 | 6.505s |
| `XlsConnectionURLResolverTest` | 3 | 0 | 0 | 0 | 0.086s |
| `XlsDatabaseMetaDataTest` | 176 | 0 | 0 | 0 | 5.842s |
| `XlsDriverIntegrationTest` | 4 | 0 | 0 | 0 | 0.755s |
| `XlsDriverStreamingTest` | 6 | 0 | 0 | 0 | — |
| `XlsFormulaTest` | 2 | 0 | 0 | 0 | — |
| `XlsResultSetAndMetaDataTest` | 2 | 0 | 0 | 0 | 0.038s |
| **Total** | **282** | **0** | **0** | **0** | — |

---

## 5. Known Suppressions, Exclusions & Deferred Items

### Documented Suppressions / Exclusions

1. **Error Prone (`@SuppressWarnings`, 6 sites)** — all required by public/JDBC API contracts:
   - `ResultSetImpl.getBigDecimal(int/String, int)`: `InlineMeSuggester` (deprecated `java.sql.ResultSet` override)
   - `AbstractXlsSheetIterator`: `IterableAndIterator` (public caller compatibility), `JavaUtilDate` (`CellValueHolder.dateValue`)
   - `XlsResultSet.getTimestamp(int)` / `XlsStreamResultSet.getTimestamp(int)`: `JavaUtilDate` (`java.sql.Date` / `Timestamp` epoch millis contract)
2. **SpotBugs (`config/spotbugs/spotBugsExcludeFilter.xml`)** — narrow, commented exclusions for JDBC driver SQL execution, `XlsDriver.openAllowedStream` / `toSafeFile` / `resolveWorkbookUrl`, `OBL_UNSATISFIED_OBLIGATION` on statement execution, `EI_EXPOSE_REP`/`2` and `CT_CONSTRUCTOR_THROW`, `SBSC_USE_STRINGBUFFER_CONCATENATION`, deprecated aliases.
3. **PMD (`config/pmd/ruleset.xml`)** — `EmptyCatchBlock` commented out; `NPathComplexity` reportLevel `1000`; `CyclomaticComplexity` methodReportLevel `100`.
4. **Dependency Analysis (`build.gradle`)** — excludes `org.scriptella:scriptella-drivers`, `com.tngtech.archunit:archunit-junit5`, `org.junit.jupiter:junit-jupiter-params`, and transitive `com.tngtech.archunit:archunit` (`janino` moved to `testRuntimeOnly`).

### Deferred Follow-Up PR Candidates

- **PMD CPD (0 duplicate blocks, down from 42)**: All duplications (`minimumTokenCount = 50`) have been eliminated via `AbstractXlsDatabaseMetaData`, `AbstractXlsConnection`, `AbstractXlsResultSetMetaData`, `AbstractXlsStatement`, `AbstractXlsResultSet`, `UnsupportedStatement`, `UnsupportedPreparedStatement`, and `UnsupportedResultSet` (**−3,205 net lines**).
- **PITest (2,523 / 2,901 killed, 87% overall / 88% test strength, Line 98%, No coverage 18)**: Re-measured after `#27`–`#29` and `#36`–`#41` (+796 new mutations vs `v7.2.1-fork.5` `1,842 / 2,105`), keeping test strength steady at **88%**. Key mutator scores: `NegateConditionalsMutator` **94%** (`1,081/1,148`), `NullReturnValsMutator` **95%** (`273/287`), `BooleanTrueReturnValsMutator` **95%** (`189/198`), `BooleanFalseReturnValsMutator` **99%** (`76/77`), `InvertNegsMutator` **100%** (`3/3`), `PrimitiveReturnsMutator` **92%** (`120/130`), `EmptyObjectReturnValsMutator` **88%** (`106/121`), `IncrementsMutator` **88%** (`14/16`), `MathMutator` **80%** (`136/169`), `VoidMethodCallMutator` **71%** (`394/557`), `ConditionalsBoundaryMutator` **67%** (`131/195`).
- **LibreOffice Calc `26.8.1.1` `OdsStreamingWriter` Verification**: Generated a 2-sheet `.ods` (`DATA` 1,050 rows + `EXTRA` 2 rows with XML special chars `& < > " '`, UTF-8 Japanese, booleans, dates, negative decimals, `0`, and `NULL`) via `writeStreaming=true`; confirmed clean headless conversion via `soffice.com` to both `.xlsx` (`Calc Office Open XML`) and re-saved `.ods` (`calc8`), with 100% row/value/type fidelity verified back via `sqlsheet` JDBC and `readStreaming=true`.

---

## 6. Runtime Dependency Licenses (17 Components)

| Dependency | Version | License |
| --- | --- | --- |
| `com.github.jsqlparser:jsqlparser` | `5.4` | Apache-2.0 |
| `com.github.pjfanning:excel-streaming-reader` | `6.0.0` | Apache-2.0 |
| `com.github.virtuald:curvesapi` | `1.08` | BSD-3-Clause |
| `com.hrakaroo:glob` | `0.9.0` | MIT |
| `com.zaxxer:SparseBitSet` | `1.3` | Apache-2.0 |
| `commons-codec:commons-codec` | `1.23.0` | Apache-2.0 |
| `commons-io:commons-io` | `2.22.0` | Apache-2.0 |
| `org.apache.commons:commons-collections4` | `4.6.0` | Apache-2.0 |
| `org.apache.commons:commons-compress` | `1.28.0` | Apache-2.0 |
| `org.apache.commons:commons-lang3` | `3.18.0` | Apache-2.0 |
| `org.apache.commons:commons-math3` | `3.6.1` | Apache-2.0 |
| `org.apache.logging.log4j:log4j-api` | `2.26.1` | Apache-2.0 |
| `org.apache.poi:poi` | `6.0.1` | Apache-2.0 |
| `org.apache.poi:poi-ooxml` | `6.0.1` | Apache-2.0 |
| `org.apache.poi:poi-ooxml-lite` | `6.0.1` | Apache-2.0 |
| `org.apache.xmlbeans:xmlbeans` | `5.4.1` | Apache-2.0 |
| `org.slf4j:slf4j-api` | `2.0.20` | MIT |

Test-only upgraded dependencies: `org.scriptella:scriptella-core:1.8.0`, `org.scriptella:scriptella-drivers:1.8.0`, `org.codehaus.janino:janino:3.1.12` (`testRuntimeOnly`), `org.junit.jupiter:junit-jupiter-*:5.14.5`, `com.tngtech.archunit:archunit-junit5:1.5.1`.

---

## 7. Step Count (Source, Configuration, and Test Reference)

Measured across Git-tracked files (`git ls-files`) at `v7.2.1-fork.7` (`5bfd2b5`):

- **Total**: Physical line count
- **Non-blank**: Excluding whitespace-only lines
- **Code (SLOC)**: Excluding blank lines and comment-only lines (`//`, `/* ... */`, `<!-- ... -->`, `#`)

> **Note**: JaCoCo's `LINE` denominator (`5,290` lines) counts executable bytecode lines only, whereas `Code (SLOC)` below includes package/import/declaration/brace/annotation lines.

### Overall Summary

| Category | Scope | Files | Total | Non-blank | Code (SLOC) |
| --- | --- | ---: | ---: | ---: | ---: |
| **Main source** | `src/main/java/**/*.java` (incl. 3 `package-info.java`) | 54 | 14,748 | 13,071 | 11,442 |
| **Production / Runtime Config & Scripts** | `src/main/resources/**` (runtime-required only) | 0 | 0 | 0 | 0 |
| **Total (Production Runtime)** | — | **54** | **14,748** | **13,071** | **11,442** |
| *Reference: Build Config & Wrapper Scripts* | `build.gradle`, `settings.gradle`, `gradle-wrapper.properties`, `gradlew`, `gradlew.bat` | 5 | 924 | 812 | 625 |
| *Reference: CI Config (GitHub Actions / Dependabot)* | `.github/workflows/*.yml`, `.github/dependabot.yml` | 6 | 291 | 252 | 248 |
| *Reference: CI / Dashboard Script* | `gradle/dashboard.gradle` | 1 | 858 | 820 | 814 |
| *Reference: Static Analysis / Formatter Config* | `checkstyle-main.xml`, `checkstyle.xml`, `eclipse-java-google-style.xml`, `ruleset.xml`, `spotBugsExcludeFilter.xml` | 5 | 604 | 575 | 537 |
| *Reference: Repository Root Config* | `.editorconfig`, `.gitattributes`, `.gitignore`, `.typos.toml` | 4 | 81 | 69 | 60 |
| *Reference: Build / CI / Quality / Ops Subtotal* | — | **21** | **2,758** | **2,528** | **2,284** |
| *Reference: Unused bundled Checkstyle XML* | `checkstyle_checks.xml`, `google_checks.xml`, `sun_checks.xml`, `suppressions.xml` | 4 | 2,094 | 1,993 | 1,817 |
| *Reference: Test source* | `src/test/java/**/*.java` | 51 | 11,849 | 10,597 | 9,695 |
| *Reference: Test XML fixtures* | `src/test/resources/*.xml` | 2 | 71 | 54 | 54 |

> **Classification note**: As a pure JDBC driver library JAR, `sqlsheet` has **no tracked runtime config files or runtime scripts** (`META-INF/sqlsheet-version.properties` is generated at build time and not tracked). Build configs and wrapper scripts (`build.gradle`, `settings.gradle`, `gradle-wrapper.properties`, `gradlew`, `gradlew.bat`), GitHub Actions workflows, dashboard scripts, static-analysis/formatter configs, and dotfiles are all classified under **Reference**. Live numbers are generated automatically by `./gradlew generateQualityDashboard` and published to GitHub Pages.

### Main Java Breakdown by Package

| Package | Files | Total | Non-blank | Code (SLOC) |
| --- | ---: | ---: | ---: | ---: |
| `com.sqlsheet` | 18 | 8,027 | 6,923 | 6,385 |
| `com.sqlsheet.stream` | 13 | 2,640 | 2,380 | 1,965 |
| `com.sqlsheet.ods` | 3 | 1,625 | 1,514 | 1,387 |
| `com.sqlsheet.parser` | 13 | 1,472 | 1,343 | 1,042 |
| `com.sqlsheet.xlsb` | 2 | 522 | 476 | 415 |
| `com.sqlsheet.vfs` | 1 | 299 | 283 | 191 |
| `com.sqlsheet.util` | 2 | 113 | 103 | 48 |
| `com.googlecode.sqlsheet` (deprecated alias) | 1 | 26 | 24 | 5 |
| `net.pcal.sqlsheet` (deprecated alias) | 1 | 24 | 23 | 4 |
| **Total** | **54** | **14,748** | **13,071** | **11,442** |

### Configuration & Script Breakdown (Reference: Build / CI / Quality / Ops)

| Group | File | Total | Non-blank | Code (SLOC) |
| --- | --- | ---: | ---: | ---: |
| *Reference: Build* | `build.gradle` | 566 | 504 | 471 |
| *Reference: Build* | `settings.gradle` | 5 | 4 | 1 |
| *Reference: Build* | `gradle/wrapper/gradle-wrapper.properties` | 7 | 7 | 7 |
| *Reference: Build* | `gradlew` | 252 | 224 | 105 |
| *Reference: Build* | `gradlew.bat` | 94 | 73 | 41 |
| *Reference: CI / Quality* | `gradle/dashboard.gradle` | 858 | 820 | 814 |
| *Reference: CI* | `.github/dependabot.yml` | 10 | 10 | 10 |
| *Reference: CI* | `.github/workflows/codeql.yml` | 42 | 35 | 34 |
| *Reference: CI* | `.github/workflows/gradle.yml` | 100 | 89 | 88 |
| *Reference: CI* | `.github/workflows/lint.yml` | 32 | 26 | 26 |
| *Reference: CI* | `.github/workflows/publish.yml` | 29 | 24 | 22 |
| *Reference: CI* | `.github/workflows/trivy.yml` | 78 | 68 | 68 |
| *Reference: Quality* | `config/checkstyle/checkstyle-main.xml` | 40 | 36 | 36 |
| *Reference: Quality* | `config/checkstyle/checkstyle.xml` | 36 | 32 | 26 |
| *Reference: Quality* | `config/formatter/eclipse-java-google-style.xml` | 337 | 337 | 337 |
| *Reference: Quality* | `config/pmd/ruleset.xml` | 108 | 95 | 75 |
| *Reference: Quality* | `config/spotbugs/spotBugsExcludeFilter.xml` | 83 | 75 | 63 |
| *Reference: Root Ops* | `.editorconfig` | 21 | 16 | 16 |
| *Reference: Root Ops* | `.gitattributes` | 14 | 12 | 12 |
| *Reference: Root Ops* | `.gitignore` | 29 | 25 | 22 |
| *Reference: Root Ops* | `.typos.toml` | 17 | 16 | 10 |
| *Subtotal* | *Reference: Build / CI / Quality / Ops (21 files)* | *2,758* | *2,528* | *2,284* |
