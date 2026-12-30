# How to Get Dependencies

> **Updated for this fork (`v7.2.1-fork.3+`)**: Maven (`pom.xml`) has been removed in favor of **Gradle**. For the complete verified runtime dependency list (19 components) and licenses, see [quality-report.md](quality-report.md) and [build.gradle](../build.gradle).

## Build from Source (Gradle)

```bash
./gradlew build
```

Generated JARs are placed under `build/libs/`.

## Current Requirements

- **Java**: JDK 17+ (`--release 17`)
- **Build tool**: Gradle Wrapper (`./gradlew` / `gradlew.bat`)

## Key Runtime Dependencies

- `org.apache.poi:poi:6.0.1`
- `org.apache.poi:poi-ooxml:6.0.1` (also powers read-only `.xlsb` via `XSSFBReader`)
- `com.github.pjfanning:excel-streaming-reader:6.0.0`
- `com.github.jsqlparser:jsqlparser:5.4`
- `com.hrakaroo:glob:0.9.0`
- `commons-io:commons-io:2.22.0`
- `org.apache.commons:commons-vfs2:2.10.0` (fixes CVE-2025-27553 / CVE-2025-30474; optional remote providers such as `httpclient5`, `jsch`, `commons-net` are added by callers as needed)
- `org.apache.commons:commons-compress:1.28.0` (CVE-2024-25710 / CVE-2024-26308 constraint)
