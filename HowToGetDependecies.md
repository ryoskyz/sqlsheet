# How to Get Dependencies

> **Updated for this fork (`v7.2.1-fork.1`)**: Maven (`pom.xml`) has been removed in favor of **Gradle**. For the complete verified runtime dependency list (17 components) and licenses, see [docs/quality-report.md](docs/quality-report.md#6-runtime-dependency-licenses-17-components) and [build.gradle](build.gradle).

## Build from Source (Gradle)

```bash
./gradlew build
```

Generated JARs are placed under `build/libs/`.

## Current Requirements (`v7.2.1-fork.1`)

- **Java**: JDK 17+ (`--release 17`)
- **Build tool**: Gradle Wrapper (`./gradlew` / `gradlew.bat`)

## Key Runtime Dependencies

- `org.apache.poi:poi:6.0.1`
- `org.apache.poi:poi-ooxml:6.0.1`
- `com.github.pjfanning:excel-streaming-reader:6.0.0`
- `com.github.jsqlparser:jsqlparser:5.4`
- `com.hrakaroo:glob:0.9.0`
- `commons-io:commons-io:2.22.0`
- `org.apache.commons:commons-compress:1.28.0` (CVE-2024-25710 / CVE-2024-26308 constraint)
