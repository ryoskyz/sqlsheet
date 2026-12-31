# Quality Report (`v7.2.1-fork.12`)

- **Base**: upstream `panchmp/sqlsheet` (`sqlsheet-7.2`)
- **Branch / Commit**: `main` (`v7.2.1-fork.12`, measured at `c0cbcad`)
- **Date**: 2027-01-01
- **Java Target**: JDK 17 (Eclipse Temurin; verified locally on OpenJDK 19.0.2 with `--release 17`)
- **Build Tool**: Gradle 8.10

---

## 1. Summary

| Category | Result | Notes |
| --- | --- | --- |
| **Unit Tests** | **362 total** / 362 passed / 0 failed / 0 errors / **0 skipped** | 61 test classes; adds arithmetic/literals/scalar functions, `ALTER TABLE RENAME TO` & `DISTINCT` aggregates, `XlsSheetIterator` `RKRecord`/`NoteRecord` regression tests, `PitestHardeningTest`, plus all prior suites |
| **JaCoCo C0 (Instruction)** | **98.28%** (`27,746 / 28,233`, missed `487`) | Gate: `>= 98.0%` (passed) |
| **JaCoCo Line** | **98.20%** (`6,474 / 6,593`, missed `119`) | Gate: `>= 98.0%` ratio (passed) |
| **JaCoCo C1 (Branch)** | **91.80%** (`3,157 / 3,439`, missed `282`) | Across 86 classes |
| **JaCoCo Method / Class** | **99.82%** (`1,678 / 1,681`) / **100.00%** (`86 / 86`) | Zero missed classes |
| **Compiler (`javac -Xlint` + Error Prone `2.36.0`)** | **0 warnings** | Reduced from 655; 6 documented `@SuppressWarnings` (see §5) |
| **Checkstyle (`main` / `test`)** | **0 violations** | `main` enforces `JavadocVariable`, `MissingJavadocType`, `MissingJavadocMethod` (`scope="package"`), and `MagicNumber` |
| **PMD (`main`, PMD 7 ruleset)** | **0 violations** | Includes `PreserveStackTrace`, `CompareObjectsWithEquals`, and `AvoidDuplicateLiterals` (`maxDuplicateLiterals = 4`, `skipAnnotations = true`) |
| **SpotBugs + FindSecBugs `1.14.0`** | **0 findings** | `effort = MAX`; outputs HTML + SARIF v2.1.0 + XML; `XlsxSheetIterator` StAX config kept inline for intraprocedural XXE checks |
| **Javadoc (`-Xdoclint:all,-missing`)** | **0 errors / 0 warnings** | Published to `/javadoc/` on GitHub Pages |
| **ArchUnit (`ArchitectureTest`)** | **5 / 5 passed** | Package isolation, `@Deprecated` checks, no stdout/stderr |
| **Dependency Analysis (`buildHealth`)** | **0 violations** | 3 runtime/wrapper test deps + 1 transitive documented (see §5) |
| **Unimplemented JDBC Exceptions** | **Unified (`0` legacy remaining)** | `SQLFeatureNotSupportedException("Not supported yet.")` for unimplemented features; `SQLException` (`SQLSTATE_INVALID_PARAMETER = "22023"` / `SQLSTATE_READ_ONLY = "25006"`) for invalid-mode and read-only conflicts |
| **PMD CPD (`minimumTokenCount = 50`)** | **0 duplicate blocks** | `ignoreFailures = false`; down from **42 → 23 → 0 (−100%, −3,205 net lines)** via abstract base classes & default-method mixins |
| **PITest Mutation Testing** | **87% killed / 87% test strength** | Measured on merged `main` (`c0cbcad`): **3,419 / 3,939 killed**, Line **6,345 / 6,473 (98%)**, **No coverage 14** |
| **LibreOffice Calc Interop (`OdsStreamingWriter`)** | **PASS (`26.8.1.1`)** | 1,050-row multi-sheet `.ods` (`& < > " '`, UTF-8 Japanese, booleans, dates, negative decimals, `0`, `NULL`) converted cleanly to `.xlsx` and round-tripped `.ods` with 100% fidelity |
| **Step Count (SLOC, Production Runtime)** | **13,941 code lines** (`17,779` total, `68` files) | Main Java `13,940` (`67` files incl. 9 `package-info.java`) + Runtime Resource `1` (`META-INF/services/java.sql.Driver`). Reference: Build/CI/Quality/Ops `2,356` (`22` files), Test Java `12,269` (`64` files). See §7 |
| **SBOM & Licenses (runtimeClasspath)** | **19 components** | 16 Apache-2.0, 2 MIT, 1 BSD-3-Clause (see `THIRD_PARTY.md`; no copyleft); `LICENSE` and `THIRD_PARTY.md` bundled in JAR `META-INF/` |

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
| CycloneDX SBOM | `3.6.1` (spec 1.6) | Software Bill of Materials (`bom.json` / `bom.xml`) | Generated (19 deps) |
| License Report | `3.1.3` | Runtime dependency license inventory | Generated (19 deps) |
| PMD CPD | `7.9.0` | Copy-paste / duplicate code detection | **0 blocks** (down from 42) |
| PITest | `1.19.0` / JUnit5 `1.2.3` | Mutation testing (`./gradlew pitest`, on demand) | **87% killed / 87% test strength** (`3,419 / 3,939`) |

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

> **Excluded by policy**: SonarQube/SonarCloud (server/token required), OWASP Dependency-Check (`NVD_API_KEY` required; covered by Trivy), gitleaks-action (org license key; covered by Trivy secret scan).  
> **Live results**: All workflows above run on GitHub Actions; see the [Quality Dashboard](https://ryoskyz.github.io/sqlsheet/quality/) for the latest published metrics and test breakdown.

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
| **Total (baseline snapshot; `v7.2.1-fork.12` has 362 tests across 61 classes — see §1 and `/quality/`)** | **282** | **0** | **0** | **0** | — |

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
- **PITest (3,419 / 3,939 killed, 87% overall / 87% test strength, Line 98%, No coverage 14)**: Re-measured on merged `main` (`c0cbcad`, +155 new mutations vs `v7.2.1-fork.11` `3,263 / 3,784`, `NO_COVERAGE` down `22 → 14`). Key mutator scores: `InvertNegsMutator` **100%** (`3/3`), `NullReturnValsMutator` **98%** (`468/480`), `NegateConditionalsMutator` **95%** (`1,516/1,599`), `BooleanFalseReturnValsMutator` **94%** (`98/104`), `PrimitiveReturnsMutator` **92%** (`157/171`), `EmptyObjectReturnValsMutator` **91%** (`150/165`), `BooleanTrueReturnValsMutator` **90%** (`217/241`), `IncrementsMutator` **90%** (`19/21`), `MathMutator` **80%** (`165/206`), `VoidMethodCallMutator` **66%** (`456/686`), `ConditionalsBoundaryMutator` **65%** (`170/263`).
- **LibreOffice Calc `26.8.1.1` `OdsStreamingWriter` Verification**: Generated a 2-sheet `.ods` (`DATA` 1,050 rows + `EXTRA` 2 rows with XML special chars `& < > " '`, UTF-8 Japanese, booleans, dates, negative decimals, `0`, and `NULL`) via `writeStreaming=true`; confirmed clean headless conversion via `soffice.com` to both `.xlsx` (`Calc Office Open XML`) and re-saved `.ods` (`calc8`), with 100% row/value/type fidelity verified back via `sqlsheet` JDBC and `readStreaming=true`.

---

## 6. Runtime Dependency Licenses (19 Components)

| Dependency | Version | License |
| --- | --- | --- |
| `com.github.jsqlparser:jsqlparser` | `5.4` | Apache-2.0 |
| `com.github.pjfanning:excel-streaming-reader` | `6.0.0` | Apache-2.0 |
| `com.github.virtuald:curvesapi` | `1.08` | BSD-3-Clause |
| `com.hrakaroo:glob` | `0.9.0` | MIT |
| `com.zaxxer:SparseBitSet` | `1.3` | Apache-2.0 |
| `commons-codec:commons-codec` | `1.23.0` | Apache-2.0 |
| `commons-io:commons-io` | `2.22.0` | Apache-2.0 |
| `commons-logging:commons-logging` | `1.3.4` | Apache-2.0 |
| `org.apache.commons:commons-collections4` | `4.6.0` | Apache-2.0 |
| `org.apache.commons:commons-compress` | `1.28.0` | Apache-2.0 |
| `org.apache.commons:commons-lang3` | `3.18.0` | Apache-2.0 |
| `org.apache.commons:commons-math3` | `3.6.1` | Apache-2.0 |
| `org.apache.commons:commons-vfs2` | `2.10.0` | Apache-2.0 |
| `org.apache.logging.log4j:log4j-api` | `2.26.1` | Apache-2.0 |
| `org.apache.poi:poi` | `6.0.1` | Apache-2.0 |
| `org.apache.poi:poi-ooxml` | `6.0.1` | Apache-2.0 |
| `org.apache.poi:poi-ooxml-lite` | `6.0.1` | Apache-2.0 |
| `org.apache.xmlbeans:xmlbeans` | `5.4.1` | Apache-2.0 |
| `org.slf4j:slf4j-api` | `2.0.20` | MIT |

Test-only upgraded dependencies: `org.scriptella:scriptella-core:1.8.0`, `org.scriptella:scriptella-drivers:1.8.0`, `org.codehaus.janino:janino:3.1.12` (`testRuntimeOnly`), `org.junit.jupiter:junit-jupiter-*:5.14.5`, `com.tngtech.archunit:archunit-junit5:1.5.1`.

---

## 7. Step Count (Source, Configuration, and Test Reference)

Measured across Git-tracked files (`git ls-files`) at `v7.2.1-fork.12` (`c0cbcad`):

- **Total**: Physical line count
- **Non-blank**: Excluding whitespace-only lines
- **Code (SLOC)**: Excluding blank lines and comment-only lines (`//`, `/* ... */`, `<!-- ... -->`, `#`)

> **Note**: JaCoCo's `LINE` denominator (`6,379` lines) counts executable bytecode lines only, whereas `Code (SLOC)` below includes package/import/declaration/brace/annotation lines.

### Overall Summary

| Category | Scope | Files | Total | Non-blank | Code (SLOC) |
| --- | --- | ---: | ---: | ---: | ---: |
| **Main source** | `src/main/java/**/*.java` (incl. 9 `package-info.java`) | 67 | 17,778 | 15,852 | 13,940 |
| **Production / Runtime Config & Scripts** | `src/main/resources/**` (`META-INF/services/java.sql.Driver`) | 1 | 1 | 1 | 1 |
| **Total (Production Runtime)** | — | **68** | **17,779** | **15,853** | **13,941** |
| *Reference: Build Config & Wrapper Scripts* | `build.gradle`, `settings.gradle`, `gradle-wrapper.properties`, `gradlew`, `gradlew.bat` | 5 | 931 | 818 | 631 |
| *Reference: CI Config (GitHub Actions / Dependabot)* | `.github/workflows/*.yml`, `.github/dependabot.yml` | 7 | 344 | 298 | 294 |
| *Reference: CI / Dashboard Script* | `gradle/dashboard.gradle` | 1 | 856 | 819 | 813 |
| *Reference: Static Analysis / Formatter Config* | `checkstyle-main.xml`, `checkstyle.xml`, `eclipse-java-google-style.xml`, `ruleset.xml`, `spotBugsExcludeFilter.xml` | 5 | 625 | 596 | 558 |
| *Reference: Repository Root Config* | `.editorconfig`, `.gitattributes`, `.gitignore`, `.typos.toml` | 4 | 81 | 69 | 60 |
| *Reference: Build / CI / Quality / Ops Subtotal* | — | **22** | **2,837** | **2,600** | **2,356** |
| *Reference: Test source* | `src/test/java/**/*.java` | 64 | 14,951 | 13,474 | 12,269 |
| *Reference: Test XML fixtures* | `src/test/resources/*.xml` | 2 | 71 | 54 | 54 |

> **Classification note**: `src/main/resources/META-INF/services/java.sql.Driver` is included in **Production / Runtime Config** because it enables JDBC 4.0+ `ServiceLoader` discovery (`META-INF/sqlsheet-version.properties` is generated at build time and not tracked). Build configs, wrapper scripts, GitHub Actions workflows, dashboard scripts, static-analysis/formatter configs, and dotfiles are classified under **Reference**. Live numbers are generated automatically by `./gradlew generateQualityDashboard` and published to GitHub Pages.

### Main Java Breakdown by Package

| Package | Files | Total | Non-blank | Code (SLOC) |
| --- | ---: | ---: | ---: | ---: |
| `com.sqlsheet` | 22 | 9,441 | 8,223 | 7,613 |
| `com.sqlsheet.stream` | 13 | 2,709 | 2,446 | 2,035 |
| `com.sqlsheet.parser` | 16 | 2,865 | 2,611 | 2,185 |
| `com.sqlsheet.ods` | 4 | 1,668 | 1,554 | 1,412 |
| `com.sqlsheet.xlsb` | 3 | 538 | 492 | 416 |
| `com.sqlsheet.vfs` | 2 | 346 | 328 | 219 |
| `com.sqlsheet.util` | 3 | 129 | 119 | 49 |
| `com.googlecode.sqlsheet` (deprecated alias) | 2 | 42 | 40 | 6 |
| `net.pcal.sqlsheet` (deprecated alias) | 2 | 40 | 39 | 5 |
| **Total** | **67** | **17,778** | **15,852** | **13,940** |

### Configuration & Script Breakdown (Reference: Build / CI / Quality / Ops)

| Group | File | Total | Non-blank | Code (SLOC) |
| --- | --- | ---: | ---: | ---: |
| *Reference: Build* | `build.gradle` | 573 | 510 | 477 |
| *Reference: Build* | `settings.gradle` | 5 | 4 | 1 |
| *Reference: Build* | `gradle/wrapper/gradle-wrapper.properties` | 7 | 7 | 7 |
| *Reference: Build* | `gradlew` | 252 | 224 | 105 |
| *Reference: Build* | `gradlew.bat` | 94 | 73 | 41 |
| *Reference: CI / Quality* | `gradle/dashboard.gradle` | 856 | 819 | 813 |
| *Reference: CI* | `.github/dependabot.yml` | 10 | 10 | 10 |
| *Reference: CI* | `.github/workflows/codeql.yml` | 42 | 35 | 34 |
| *Reference: CI* | `.github/workflows/gradle.yml` | 102 | 91 | 90 |
| *Reference: CI* | `.github/workflows/lint.yml` | 32 | 26 | 26 |
| *Reference: CI* | `.github/workflows/publish.yml` | 29 | 24 | 22 |
| *Reference: CI* | `.github/workflows/release.yml` | 51 | 44 | 44 |
| *Reference: CI* | `.github/workflows/trivy.yml` | 78 | 68 | 68 |
| *Reference: Quality* | `config/checkstyle/checkstyle-main.xml` | 53 | 49 | 49 |
| *Reference: Quality* | `config/checkstyle/checkstyle.xml` | 36 | 32 | 26 |
| *Reference: Quality* | `config/formatter/eclipse-java-google-style.xml` | 337 | 337 | 337 |
| *Reference: Quality* | `config/pmd/ruleset.xml` | 116 | 103 | 83 |
| *Reference: Quality* | `config/spotbugs/spotBugsExcludeFilter.xml` | 83 | 75 | 63 |
| *Reference: Root Ops* | `.editorconfig` | 21 | 16 | 16 |
| *Reference: Root Ops* | `.gitattributes` | 14 | 12 | 12 |
| *Reference: Root Ops* | `.gitignore` | 29 | 25 | 22 |
| *Reference: Root Ops* | `.typos.toml` | 17 | 16 | 10 |
| *Subtotal* | *Reference: Build / CI / Quality / Ops (22 files)* | *2,837* | *2,600* | *2,356* |
