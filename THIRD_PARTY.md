# Third-Party Notices and License Inventory

**SQLSheet** itself is licensed under the **Apache License, Version 2.0** (see [LICENSE](LICENSE)).

This file lists third-party libraries and tools used by SQLSheet, separated into:
- **Runtime dependencies** (direct and transitive) resolved on `runtimeClasspath`
- **Optional remote protocol client libraries** (not bundled; supplied by callers only for remote schemes)
- **Development, test, static-analysis, and build dependencies** (not bundled in the published JAR)

> Runtime versions and licenses below were generated directly from `./gradlew generateLicenseReport`
> (`build/reports/dependency-license/index.json`).

---

## 1. Direct Runtime Dependencies

| Artifact | Version | Scope | License | Project URL |
| --- | --- | --- | --- | --- |
| `org.apache.poi:poi` | `6.0.1` | `api` | Apache License, Version 2.0 | https://poi.apache.org/ |
| `org.apache.commons:commons-vfs2` | `2.10.0` | `api` | Apache-2.0 | https://commons.apache.org/proper/commons-vfs/ |
| `org.apache.poi:poi-ooxml` | `6.0.1` | `implementation` | Apache License, Version 2.0 | https://poi.apache.org/ |
| `com.github.pjfanning:excel-streaming-reader` | `6.0.0` | `implementation` | The Apache License, Version 2.0 | https://github.com/pjfanning/excel-streaming-reader |
| `com.github.jsqlparser:jsqlparser` | `5.4` | `implementation` | The Apache Software License, Version 2.0 | https://github.com/JSQLParser/JSqlParser |
| `commons-io:commons-io` | `2.22.0` | `implementation` (pinned) | Apache-2.0 | https://commons.apache.org/proper/commons-io/ |
| `com.hrakaroo:glob` | `0.9.0` | `implementation` | MIT License | https://github.com/hrakaroo/glob-library-java |
| `org.apache.commons:commons-compress` | `1.28.0` | `api` constraint (`CVE-2024-25710`, `CVE-2024-26308`) | Apache-2.0 | https://commons.apache.org/proper/commons-compress/ |

## 2. Transitive Runtime Dependencies

| Artifact | Version | License | Project URL |
| --- | --- | --- | --- |
| `com.github.virtuald:curvesapi` | `1.08` | BSD-3-Clause (BSD License) | https://github.com/virtuald/curvesapi |
| `com.zaxxer:SparseBitSet` | `1.3` | The Apache Software License, Version 2.0 | https://github.com/brettwooldridge/SparseBitSet |
| `commons-codec:commons-codec` | `1.23.0` | Apache-2.0 | https://commons.apache.org/proper/commons-codec/ |
| `commons-logging:commons-logging` | `1.3.4` | Apache-2.0 | https://commons.apache.org/proper/commons-logging/ |
| `org.apache.commons:commons-collections4` | `4.6.0` | Apache-2.0 | https://commons.apache.org/proper/commons-collections/ |
| `org.apache.commons:commons-lang3` | `3.18.0` | Apache-2.0 | https://commons.apache.org/proper/commons-lang/ |
| `org.apache.commons:commons-math3` | `3.6.1` | Apache License, Version 2.0 | http://commons.apache.org/proper/commons-math/ |
| `org.apache.logging.log4j:log4j-api` | `2.26.1` | Apache-2.0 | https://logging.apache.org/log4j/2.x/ |
| `org.apache.poi:poi-ooxml-lite` | `6.0.1` | Apache License, Version 2.0 | https://poi.apache.org/ |
| `org.apache.xmlbeans:xmlbeans` | `5.4.1` | The Apache Software License, Version 2.0 | https://xmlbeans.apache.org/ |
| `org.slf4j:slf4j-api` | `2.0.20` | MIT | http://www.slf4j.org |

> **Runtime license summary**: All 19 resolved runtime artifacts use permissive licenses (`Apache-2.0`: 16, `MIT`: 2, `BSD-3-Clause`: 1). No copyleft (GPL/LGPL/EPL) libraries are included on `runtimeClasspath`.

## 3. Optional Remote Protocol Client Libraries (Not Bundled)

`org.apache.commons:commons-vfs2` itself is a **required** runtime dependency (listed in Section 1 above) and handles all `file:`, `classpath:`, and local/in-memory/archive VFS2 connections. Only external protocol client libraries for **remote** schemes (such as `httpclient5` for HTTP/HTTPS, `commons-net` for FTP/FTPS, or `jsch` for SFTP) are **not** bundled and must be added to the application classpath by the caller if those remote schemes are used (along with connection property `allowRemote=true`).

## 4. Development, Test & Static Analysis Dependencies (Not Bundled)

These dependencies are used only during compilation, testing, static analysis, or documentation generation and are **not** packaged with the SQLSheet runtime artifact.

| Artifact | Version | Configuration | License | Role |
| --- | --- | --- | --- | --- |
| `org.junit.jupiter:junit-jupiter-api` | `5.14.5` | `testImplementation` | Eclipse Public License v2.0 | JUnit 5 test API |
| `org.junit.jupiter:junit-jupiter-engine` | `5.14.5` | `testRuntimeOnly` | Eclipse Public License v2.0 | JUnit 5 test engine |
| `org.junit.jupiter:junit-jupiter-params` | `5.14.5` | `testImplementation` | Eclipse Public License v2.0 | JUnit 5 parameterized tests |
| `com.tngtech.archunit:archunit-junit5` | `1.5.1` | `testImplementation` | The Apache Software License, Version 2.0 | Architecture rule checks |
| `org.scriptella:scriptella-core` | `1.8.0` | `testImplementation` | The Apache Software License, Version 2.0 | Scriptella ETL integration tests |
| `org.scriptella:scriptella-drivers` | `1.8.0` | `testImplementation` | The Apache Software License, Version 2.0 | Scriptella drivers for tests |
| `org.codehaus.janino:janino` | `3.1.12` | `testRuntimeOnly` | BSD-3-Clause | Scriptella Java expression driver in tests |
| `de.vandermeer:asciitable` | `0.3.2` | `testImplementation` | Apache License, Version 2.0 | ASCII table formatting in tests |
| `com.h3xstream.findsecbugs:findsecbugs-plugin` | `1.14.0` | `spotbugsPlugins` | GNU Lesser General Public License (LGPL) | Security bug patterns for SpotBugs (build/CI only) |
| `com.google.errorprone:error_prone_core` | `2.36.0` | `errorprone` | Apache 2.0 | Compiler-level static analysis (build/CI only) |
| `com.manticore-projects.tools:xml-doclet` | `1.0.5` | `xmlDoclet` (on-demand) | Apache License, Version 2.0 | Optional XML/RST Javadoc generation (`xmldoc` task) |

> **Note**: Copyleft/weak-copyleft tools (`findsecbugs-plugin` under LGPL, `junit-jupiter-*` under EPL-2.0) are strictly development/CI-only and are not redistributed with SQLSheet.

## 5. Build & Quality Gradle Plugins (Development / CI Only)

| Plugin ID | Version | Required / Optional |
| --- | --- | --- |
| `com.github.spotbugs` | `6.5.15` | Required (`check` / CI) |
| `com.diffplug.spotless` | `8.12.0` | Required (`check` / CI) |
| `net.ltgt.errorprone` | `4.1.0` | Required (`compileJava` / CI) |
| `de.aaschmid.cpd` | `3.5` (PMD CPD `7.9.0`) | Required (`check` / CI) |
| `com.autonomousapps.dependency-analysis` | `2.19.0` | Optional (`buildHealth`) |
| `org.cyclonedx.bom` | `3.6.1` | Optional (`cyclonedxDirectBom` / SBOM) |
| `com.github.jk1.dependency-license-report` | `3.1.3` | Optional (`generateLicenseReport`) |
| `info.solidsoft.pitest` | `1.19.0` (junit5 plugin `1.2.3`) | Optional (`pitest` mutation testing) |
| `de.undercouch.download` | `5.7.0` | Optional (legacy tasks) |
| `org.hidetake.ssh` | `2.12.0` | Optional (`upload` task) |
| `se.bjurr.gitchangelog.git-changelog-gradle-plugin` | `2.0.0` | Optional (`gitChangelogTask`) |

Gradle wrapper version: **`8.10`** (`gradle/wrapper/gradle-wrapper.properties`).

## 6. Regenerating Dependency & License Reports

```bash
# Generate runtime dependency license JSON and HTML reports
./gradlew generateLicenseReport

# Generate CycloneDX SBOM (JSON and XML)
./gradlew cyclonedxDirectBom
```

Reports are written under `build/reports/dependency-license/` and `build/reports/ci/cyclonedx/`.
