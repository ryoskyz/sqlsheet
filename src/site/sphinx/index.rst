.. meta::
   :description: Java Database Connection Driver for Excel and LibreOffice Calc spreadsheets
   :keywords: java sql jdbc excel xlsx xls xlsm xlsb libreoffice ods vfs2 spreadsheet

###########################
Java SQL Sheet Library
###########################

**SQLSheet** is a JDBC driver on top of Apache POI, Apache Commons VFS 2, and a self-contained ODF
codec for working with **Excel** and **LibreOffice Calc** spreadsheets using SQL statements:

- ``SELECT FROM`` (including ``WHERE`` and ``ORDER BY``)
- ``INSERT INTO``
- ``UPDATE`` and ``DELETE FROM`` (non-streaming writable formats)
- ``CREATE TABLE``
- ``DROP TABLE``

Supported Formats
=================

- Read / write: ``.xls``, ``.xlsx``, ``.ods``
- Read-only: ``.xlsm``, ``.xlsb`` (and read-only VFS2 sources such as ``zip:file:`` / ``classpath:``)
- Out of scope: CSV / TSV and template/add-in formats

Documentation and Reports
=========================

- Project overview, versioning, and Gradle usage: ``README.md``
- Release history: ``CHANGELOG.md``
- Test, coverage, and static analysis report: ``docs/quality-report.md``
- How-to guides: ``docs/HowTo*.md``
- API documentation: generate locally with ``./gradlew javadoc`` (output under ``build/docs/javadoc/``)
