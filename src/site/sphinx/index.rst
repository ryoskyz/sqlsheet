.. meta::
   :description: Java Database Connection Driver for Excel and LibreOffice Calc spreadsheets
   :keywords: java sql jdbc excel xlsx xls libreoffice ods spreadsheet

###########################
Java SQL Sheet Library
###########################

**SQLSheet** is a JDBC driver on top of Apache POI (plus a self-contained ODF codec) for reading
and writing **Excel** (``.xls`` / ``.xlsx``) and **LibreOffice Calc** (``.ods``) spreadsheets
using SQL statements:

- ``SELECT FROM``
- ``INSERT INTO``
- ``DELETE FROM``
- ``CREATE TABLE``
- ``DROP TABLE``

Documentation and Reports
=========================

- Project overview, versioning, and Gradle usage: ``README.md``
- Release history: ``CHANGELOG.md``
- Test, coverage, and static analysis report: ``docs/quality-report.md``
- How-to guides: ``docs/HowTo*.md``
- API documentation: generate locally with ``./gradlew javadoc`` (output under ``build/docs/javadoc/``)
