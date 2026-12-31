# Introduction

When reading/writing excel file with POI it consumes a lot of memory for parsing content, making a memory requirement ~3Gb for processing of excel file of size ~20Mb. Provided details below on how to make use of streaming API provided by POI to process large files.

# Details

There are streaming API which enables streaming for reading and streaming for writing. Streaming allows excel files processing with very low memory footprint.
* http://poi.apache.org/spreadsheet/how-to.html#event_api
* http://poi.apache.org/spreadsheet/how-to.html#xssf_sax_api
* http://poi.apache.org/spreadsheet/how-to.html#sxssf

[sqlsheet](http://code.google.com/p/sqlsheet) starting from [version 6.1](http://sqlsheet.googlecode.com/svn/maven2/com/google/code/sqlsheet/) supports both modes. To enable streaming you need to pass specific preference in JDBC url:

### Read streaming
* Parameter to enable read streaming: *readStreaming*
```
url="jdbc:xls:file:test.xlsx?readStreaming=true"
```
* When read streaming is enabled, you cannot modify the file (the connection is read-only).
* Supported formats: **`.xls`** (`XlsRowStream` / `XlsSheetIterator`), **`.xlsx`** / **`.xlsm`** (`StreamingReader`), **`.ods`** (lazy StAX `OdsRowStream`), and **`.xlsb`** (`XlsbRowStream` / `XSSFBReader`).
* Constant-memory `WHERE`/`ILIKE`, `LIMIT`, `OFFSET`, and column projection (`SELECT col [AS alias]`) are supported across all 5 read-streaming formats; `ORDER BY` and `DISTINCT` are rejected with `SQLFeatureNotSupportedException("Not supported yet.")` in read-streaming mode.

### Write streaming
* Parameter to enable write streaming: *writeStreaming*
```
url="jdbc:xls:file:test.xlsx?writeStreaming=true"
```
* Supported formats: **`.xlsx`** (Apache POI `SXSSFWorkbook`, flushing rows beyond the 1,000-row window to temporary disk storage on `close()`) and **`.ods`** (constant-memory StAX `OdsStreamingWriter`, writing temporary XML fragments and streaming them into the ZIP archive on `close()`).
* Unsupported for `.xls`, `.xlsm`, and `.xlsb` (explicitly throws `SQLFeatureNotSupportedException("Not supported yet.")`).
* Verified end-to-end in `XlsDriverStreamingTest`, `StreamingExpansionTest`, and `VfsSupportTest`.
