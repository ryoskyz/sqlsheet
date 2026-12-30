# Introduction

> **Note (fork baseline `v7.2.1-fork.1`)**: The legacy `scriptella.javaforge.com` and Google Code links below are obsolete. In this repository's Gradle test configuration, Scriptella and Janino use `org.scriptella:scriptella-core:1.8.0`, `org.scriptella:scriptella-drivers:1.8.0`, and `org.codehaus.janino:janino:3.1.12` (`testRuntimeOnly`). See [HowToGetDependecies.md](HowToGetDependecies.md) and [docs/quality-report.md](docs/quality-report.md).

You need to download [scriptella](http://scriptella.javaforge.com/download.html) , [sqlsheet driver](http://code.google.com/p/sqlsheet/downloads)  and it's [dependencies](HowToGetDependecies.md) .


# Details

Follow the steps:
* Download [scriptella](http://scriptella.javaforge.com/download.html) binary distribution
* Unpack it and add a ${SCRIPTELLA_DIR}/bin to a system PATH variable
 * Use set PATH=%PATH%;SCRIPTELLA_DIR\bin for Windows
 * Use export PATH=${PATH}:SCRIPTELLA_DIR/bin for Unix
* Check if JRE has been installed correctly by running:
```bash
java -version
```
* Check if scriptella has been installed correctly by running:
```bash
scriptella -version
```
* Put [ sqlsheet](http://code.google.com/p/sqlsheet/downloads) driver to  the ${SCRIPTELLA_DIR}/lib directory
* Put sqlsheet driver [dependencies](HowToGetDependecies.md)  to the ${SCRIPTELLA_DIR}/lib directory
* Put [janino.jar](http://dist.codehaus.org/janino/changelog.html) and [commons-compiler.jar](http://dist.codehaus.org/janino/changelog.html) to the ${SCRIPTELLA_DIR}/lib directory
* Download [test](http://code.google.com/p/sqlsheet/downloads/detail?name=xls_test.xml) script
* Execute test script:
```bash
scriptella xls_test.xml
```
* Check generated XLS/XLSX files
* Enjoy!
