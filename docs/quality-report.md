# Quality Report (`7.2.1-fork.1-SNAPSHOT`)

- **Base**: upstream `panchmp/sqlsheet` (`sqlsheet-7.2`)
- **Branch / Commit**: `fix/static-analysis-and-tests` (`47393ac`)
- **Date**: 2026-12-30
- **Java Target**: JDK 17 (Eclipse Temurin; verified locally on OpenJDK 19.0.2 with `--release 17`)
- **Build Tool**: Gradle 8.10

---

## 1. Summary

| Category | Result | Notes |
| --- | --- | --- |
| **Unit Tests** | **265 total** / 264 passed / 0 failed / 0 errors / **1 skipped** | Pre-existing `@Disabled` in `XlsDriverStreamingTest`; exact boundary tests added in `ResultSetImplTest` |
| **JaCoCo C0 (Instruction)** | **98.03%** (`11,809 / 12,046`, missed `237`) | Gate: `>= 98.0%` (passed); denominator shrank **−27.0%** (`16,512 → 12,046`) via deduplication |
| **JaCoCo Line** | **97.92%** (`2,780 / 2,839`, missed `59`) | Gate: `MISSEDCOUNT <= 60` (passed) |
| **JaCoCo C1 (Branch)** | **90.22%** (`932 / 1,033`, missed `101`) | Improved from 89.9% (missed `110 → 101`) |
| **Compiler (`javac -Xlint` + Error Prone `2.36.0`)** | **0 warnings** | Reduced from 655; 6 documented `@SuppressWarnings` (see §5) |
| **Checkstyle (`main` / `test`)** | **0 violations** | `main` enforces `JavadocVariable`, `MissingJavadocType`, `MissingJavadocMethod` (`scope="package"`) |
| **PMD (`main`, PMD 7 ruleset)** | **0 violations** | 10 deprecated PMD 6 rules migrated; 0 deprecation notices |
| **SpotBugs + FindSecBugs `1.14.0`** | **0 findings** | Outputs HTML + SARIF v2.1.0 + XML; narrow exclusion filter (see §5) |
| **Javadoc (`-Xdoclint:all,-missing`)** | **0 errors / 0 warnings** | 2 malformed nested `<a>` tags fixed |
| **ArchUnit (`ArchitectureTest`)** | **5 / 5 passed** | Package isolation, `@Deprecated` checks, no stdout/stderr |
| **Dependency Analysis (`buildHealth`)** | **0 violations** | 3 runtime/wrapper test deps + 1 transitive documented (see §5) |
| **Unimplemented JDBC Exceptions** | **Unified (`0` legacy remaining)** | All use `SQLFeatureNotSupportedException("Not supported yet.")` via `XlsDriver.notSupported()` |
| **PMD CPD (`minimumTokenCount = 50`)** | **23 duplicate blocks** | Down from **42 → 23 (−45%, −2,543 net lines)** via abstract base classes & default-method mixins |
| **PITest Mutation Testing** | **95% killed / 95% test strength** | Measured at `47393ac`: **1,301 / 1,374 killed** (`SURVIVED` `78 → 63`, `ConditionalsBoundary` `80% → 92%`) |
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
| PMD CPD | `7.9.0` | Copy-paste / duplicate code detection | 42 blocks (info only) |
| PITest | `1.19.0` / JUnit5 `1.2.3` | Mutation testing (`./gradlew pitest`, on demand) | **95% killed** (`1,301 / 1,374`, at `47393ac`) |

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
| `.github/dependabot.yml` | Dependabot | Weekly updates for `gradle`, `maven`, `github-actions` |
| `.github/workflows/publish.yml` | Snapshot publish (JDK 17) | Maven snapshot publication |

> **Note**: Workflows above have not been executed on GitHub Actions yet; verify results after the first push.  
> **Excluded by policy**: SonarQube/SonarCloud (server/token required), OWASP Dependency-Check (`NVD_API_KEY` required; covered by Trivy), gitleaks-action (org license key; covered by Trivy secret scan).  
> **Spotless**: Configured with `ratchetFrom 'origin/master'`; cannot run locally until `origin/master` exists.

---

## 3. JaCoCo Coverage by Class

| Class | C0 Instruction | Line | C1 Branch |
| --- | --- | --- | --- |
| `com.googlecode.sqlsheet.Driver` | 100.0% (3/3) | 100.0% (1/1) | N/A |
| `com.sqlsheet.ResultSetImpl` | 100.0% (1,844/1,844) | 100.0% (344/344) | 96.6% (114/118) |
| `com.sqlsheet.XlsConnection` | 99.7% (287/288) | 100.0% (88/88) | 85.7% (12/14) |
| `com.sqlsheet.XlsDatabaseMetaData` | 99.9% (2,919/2,923) | 100.0% (334/334) | 90.9% (60/66) |
| `com.sqlsheet.XlsDriver` | 92.9% (627/675) | 93.9% (153/163, missed 10) | 90.6% (87/96) |
| `com.sqlsheet.XlsPreparedStatement` | 98.9% (449/454) | 99.3% (133/134, missed 1) | 93.8% (30/32) |
| `com.sqlsheet.XlsPreparedStatement$1` | 100.0% (23/23) | 100.0% (4/4) | N/A |
| `com.sqlsheet.XlsResultSet` | 96.7% (1,777/1,838) | 95.8% (454/474, missed 20) | 85.8% (145/169) |
| `com.sqlsheet.XlsResultSetMetaData` | 100.0% (390/390) | 100.0% (99/99) | 100.0% (44/44) |
| `com.sqlsheet.XlsStatement` | 97.7% (542/555) | 97.9% (139/142, missed 3) | 89.6% (43/48) |
| `com.sqlsheet.parser.JdbcParameter` | 100.0% (5/5) | 100.0% (1/1) | N/A |
| `com.sqlsheet.parser.SqlSheetParser` (+4 anon) | 100.0% (482/482) | 100.0% (102/102) | 96.3% (52/54) |
| `com.sqlsheet.stream.AbstractXlsSheetIterator` | 98.3% (235/239) | 96.4% (53/55, missed 2) | 87.5% (14/16) |
| `com.sqlsheet.stream.AbstractXlsSheetIterator$CellValueHolder` | 100.0% (35/35) | 100.0% (9/9) | 100.0% (6/6) |
| `com.sqlsheet.stream.XlsSheetIterator` (+inner) | 92.7% (480/518) | 92.9% (145/156, missed 11) | 92.1% (58/63) |
| `com.sqlsheet.stream.XlsStreamConnection` | 100.0% (257/257) | 100.0% (87/87) | 87.5% (7/8) |
| `com.sqlsheet.stream.XlsStreamDatabaseMetaData` | 99.1% (2,883/2,909) | 99.1% (326/329, missed 3) | 85.9% (55/64) |
| `com.sqlsheet.stream.XlsStreamingResultSetMetaData` | 98.5% (338/343) | 98.8% (81/82, missed 1) | 92.5% (37/40) |
| `com.sqlsheet.stream.XlsStreamPreparedStatement` | 98.7% (378/383) | 99.2% (119/120, missed 1) | 87.5% (21/24) |
| `com.sqlsheet.stream.XlsStreamResultSet` | 99.4% (1,235/1,243) | 99.7% (326/327, missed 1) | 85.3% (93/109) |
| `com.sqlsheet.stream.XlsStreamStatement` | 100.0% (269/269) | 100.0% (84/84) | 85.7% (12/14) |
| `com.sqlsheet.stream.XlsxSheetIterator` | 93.4% (241/258) | 93.3% (70/75, missed 5) | 90.3% (28/31) |
| `com.sqlsheet.stream.XlsxSheetIterator$XssfDataType` | 100.0% (39/39) | 100.0% (2/2) | N/A |
| `com.sqlsheet.stream.XlsxSheetIterator$XSSFSheetEventHandler` | 95.6% (476/498) | 97.4% (113/116, missed 3) | 84.1% (58/69) |
| `com.sqlsheet.util.SafeXml` | 100.0% (38/38) | 100.0% (13/13) | 50.0% (1/2) |
| `net.pcal.sqlsheet.XlsDriver` | 100.0% (3/3) | 100.0% (1/1) | N/A |
| **Total** | **98.4% (16,255/16,512)** | **98.2% (3,281/3,342)** | **89.9% (977/1,087)** |

---

## 4. Unit Test Results (33 Test Classes)

| Test Class | Tests | Failed | Errors | Skipped | Time |
| --- | ---: | ---: | ---: | ---: | ---: |
| `ArchitectureTest` | 5 | 0 | 0 | 0 | 0.233s |
| `Bug8Test` | 1 | 0 | 0 | 0 | 1.229s |
| `Bug9Test` | 2 | 0 | 0 | 0 | 0.283s |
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
| `NearHundredCoverageTest` | 3 | 0 | 0 | 0 | 0.126s |
| `parser.SqlSheetParserTest` | 2 | 0 | 0 | 0 | 0.029s |
| `PushToHundredTest` | 2 | 0 | 0 | 0 | 0.143s |
| `ResultSetImplTest` | 1 | 0 | 0 | 0 | 0.007s |
| `SecurityHardeningTest` | 7 | 0 | 0 | 0 | 0.243s |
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
| `XlsDriverStreamingTest` | 5 | 0 | 0 | 1 | 4.817s |
| `XlsFormulaTest` | 1 | 0 | 0 | 0 | 0.003s |
| `XlsResultSetAndMetaDataTest` | 2 | 0 | 0 | 0 | 0.038s |
| **Total** | **265** | **0** | **0** | **1** | — |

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

- **PMD CPD (23 duplicate blocks, down from 42)**: All major stub/metadata/connection/resultset duplications have been extracted into `AbstractXlsDatabaseMetaData`, `AbstractXlsConnection`, `AbstractXlsResultSetMetaData`, `UnsupportedPreparedStatement`, and `UnsupportedResultSet` (**−2,543 net lines**). Remaining largest block is `XlsPreparedStatement` ↔ `XlsStreamPreparedStatement` parameter setters (104 lines) and `XlsStatement` ↔ `XlsStreamStatement` (67 lines).
- **PITest (63 surviving mutations at `47393ac`, down from 78)**: `ResultSetImpl` survivors dropped **`25 → 6`** (−76%), `ConditionalsBoundaryMutator` jumped **`80% → 92%`** (only 8 remaining), `BooleanFalseReturnValsMutator` reached **100% (57/57)**, `MathMutator` reached **98% (126/128)**. Top remaining classes: `XlsResultSet` (17), `XlsDriver` (11), `XlsxSheetIterator` (8).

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
