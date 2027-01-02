/*
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except in compliance with
 * the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License is distributed on
 * an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied. See the License for the
 * specific language governing permissions and limitations under the License.
 */
package com.sqlsheet;

import com.sqlsheet.stream.XlsStreamingResultSetMetaData;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;
import java.time.LocalDate;

class FullMetaDataCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static void exerciseAllDatabaseMetaDataMethods(DatabaseMetaData md) throws SQLException {
        Assertions.assertFalse(md.allProceduresAreCallable());
        Assertions.assertTrue(md.allTablesAreSelectable());
        Assertions.assertNotNull(md.getURL());
        Assertions.assertNotNull(md.getUserName());
        Assertions.assertFalse(md.isReadOnly());
        Assertions.assertTrue(md.nullsAreSortedHigh());
        Assertions.assertFalse(md.nullsAreSortedLow());
        Assertions.assertTrue(md.nullsAreSortedAtStart());
        Assertions.assertFalse(md.nullsAreSortedAtEnd());
        Assertions.assertNotNull(md.getDatabaseProductName());
        Assertions.assertNotNull(md.getDatabaseProductVersion());
        Assertions.assertNotNull(md.getDriverName());
        Assertions.assertNotNull(md.getDriverVersion());
        Assertions.assertEquals(7, md.getDriverMajorVersion());
        Assertions.assertEquals(2, md.getDriverMinorVersion());
        Assertions.assertTrue(md.usesLocalFiles());
        Assertions.assertFalse(md.usesLocalFilePerTable());
        Assertions.assertTrue(md.supportsMixedCaseIdentifiers());
        Assertions.assertFalse(md.storesUpperCaseIdentifiers());
        Assertions.assertFalse(md.storesLowerCaseIdentifiers());
        Assertions.assertTrue(md.storesMixedCaseIdentifiers());
        Assertions.assertTrue(md.supportsMixedCaseQuotedIdentifiers());
        Assertions.assertFalse(md.storesUpperCaseQuotedIdentifiers());
        Assertions.assertFalse(md.storesLowerCaseQuotedIdentifiers());
        Assertions.assertTrue(md.storesMixedCaseQuotedIdentifiers());
        Assertions.assertEquals("\"", md.getIdentifierQuoteString());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::getSQLKeywords);
        Assertions.assertEquals("", md.getNumericFunctions());
        Assertions.assertEquals("", md.getStringFunctions());
        Assertions.assertEquals("", md.getSystemFunctions());
        Assertions.assertEquals("", md.getTimeDateFunctions());
        Assertions.assertEquals("", md.getSearchStringEscape());
        Assertions.assertEquals("", md.getExtraNameCharacters());
        Assertions.assertFalse(md.supportsAlterTableWithAddColumn());
        Assertions.assertFalse(md.supportsAlterTableWithDropColumn());
        Assertions.assertFalse(md.supportsColumnAliasing());
        Assertions.assertFalse(md.nullPlusNonNullIsNull());
        Assertions.assertFalse(md.supportsConvert());
        Assertions.assertFalse(md.supportsConvert(Types.VARCHAR, Types.DOUBLE));
        Assertions.assertFalse(md.supportsTableCorrelationNames());
        Assertions.assertFalse(md.supportsDifferentTableCorrelationNames());
        Assertions.assertFalse(md.supportsExpressionsInOrderBy());
        Assertions.assertFalse(md.supportsOrderByUnrelated());
        Assertions.assertFalse(md.supportsGroupBy());
        Assertions.assertFalse(md.supportsGroupByUnrelated());
        Assertions.assertFalse(md.supportsGroupByBeyondSelect());
        Assertions.assertFalse(md.supportsLikeEscapeClause());
        Assertions.assertFalse(md.supportsMultipleResultSets());
        Assertions.assertFalse(md.supportsMultipleTransactions());
        Assertions.assertFalse(md.supportsNonNullableColumns());
        Assertions.assertTrue(md.supportsMinimumSQLGrammar());
        Assertions.assertFalse(md.supportsCoreSQLGrammar());
        Assertions.assertFalse(md.supportsExtendedSQLGrammar());
        Assertions.assertFalse(md.supportsANSI92EntryLevelSQL());
        Assertions.assertFalse(md.supportsANSI92IntermediateSQL());
        Assertions.assertFalse(md.supportsANSI92FullSQL());
        Assertions.assertFalse(md.supportsIntegrityEnhancementFacility());
        Assertions.assertFalse(md.supportsOuterJoins());
        Assertions.assertFalse(md.supportsFullOuterJoins());
        Assertions.assertFalse(md.supportsLimitedOuterJoins());
        Assertions.assertEquals("Filename", md.getSchemaTerm());
        Assertions.assertEquals("Procedure", md.getProcedureTerm());
        Assertions.assertEquals("Folder", md.getCatalogTerm());
        Assertions.assertFalse(md.isCatalogAtStart());
        Assertions.assertEquals(".", md.getCatalogSeparator());
        Assertions.assertFalse(md.supportsSchemasInDataManipulation());
        Assertions.assertFalse(md.supportsSchemasInProcedureCalls());
        Assertions.assertFalse(md.supportsSchemasInTableDefinitions());
        Assertions.assertFalse(md.supportsSchemasInIndexDefinitions());
        Assertions.assertFalse(md.supportsSchemasInPrivilegeDefinitions());
        Assertions.assertFalse(md.supportsCatalogsInDataManipulation());
        Assertions.assertFalse(md.supportsCatalogsInProcedureCalls());
        Assertions.assertFalse(md.supportsCatalogsInTableDefinitions());
        Assertions.assertFalse(md.supportsCatalogsInIndexDefinitions());
        Assertions.assertFalse(md.supportsCatalogsInPrivilegeDefinitions());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::supportsPositionedDelete);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::supportsPositionedUpdate);
        Assertions.assertFalse(md.supportsSelectForUpdate());
        Assertions.assertFalse(md.supportsStoredProcedures());
        Assertions.assertFalse(md.supportsSubqueriesInComparisons());
        Assertions.assertFalse(md.supportsSubqueriesInExists());
        Assertions.assertFalse(md.supportsSubqueriesInIns());
        Assertions.assertFalse(md.supportsSubqueriesInQuantifieds());
        Assertions.assertFalse(md.supportsCorrelatedSubqueries());
        Assertions.assertFalse(md.supportsUnion());
        Assertions.assertFalse(md.supportsUnionAll());
        Assertions.assertFalse(md.supportsOpenCursorsAcrossCommit());
        Assertions.assertFalse(md.supportsOpenCursorsAcrossRollback());
        Assertions.assertFalse(md.supportsOpenStatementsAcrossCommit());
        Assertions.assertFalse(md.supportsOpenStatementsAcrossRollback());
        Assertions.assertEquals(0, md.getMaxBinaryLiteralLength());
        Assertions.assertEquals(256, md.getMaxCharLiteralLength());
        Assertions.assertEquals(256, md.getMaxColumnNameLength());
        Assertions.assertEquals(0, md.getMaxColumnsInGroupBy());
        Assertions.assertEquals(0, md.getMaxColumnsInIndex());
        Assertions.assertEquals(0, md.getMaxColumnsInOrderBy());
        Assertions.assertEquals(0, md.getMaxColumnsInSelect());
        Assertions.assertEquals(256, md.getMaxColumnsInTable());
        Assertions.assertEquals(1024, md.getMaxConnections());
        Assertions.assertEquals(0, md.getMaxCursorNameLength());
        Assertions.assertEquals(0, md.getMaxIndexLength());
        Assertions.assertEquals(256, md.getMaxSchemaNameLength());
        Assertions.assertEquals(0, md.getMaxProcedureNameLength());
        Assertions.assertEquals(256, md.getMaxCatalogNameLength());
        Assertions.assertTrue(md.getMaxRowSize() > 0);
        Assertions.assertTrue(md.doesMaxRowSizeIncludeBlobs());
        Assertions.assertEquals(Integer.MAX_VALUE, md.getMaxStatementLength());
        Assertions.assertEquals(Integer.MAX_VALUE, md.getMaxStatements());
        Assertions.assertEquals(32, md.getMaxTableNameLength());
        Assertions.assertEquals(1, md.getMaxTablesInSelect());
        Assertions.assertEquals(0, md.getMaxUserNameLength());
        Assertions.assertEquals(Connection.TRANSACTION_NONE, md.getDefaultTransactionIsolation());
        Assertions.assertFalse(md.supportsTransactions());
        Assertions.assertTrue(md.supportsTransactionIsolationLevel(Connection.TRANSACTION_NONE));
        Assertions.assertFalse(md.supportsTransactionIsolationLevel(Connection.TRANSACTION_READ_COMMITTED));
        Assertions.assertFalse(md.supportsDataDefinitionAndDataManipulationTransactions());
        Assertions.assertFalse(md.supportsDataManipulationTransactionsOnly());
        Assertions.assertFalse(md.dataDefinitionCausesTransactionCommit());
        Assertions.assertFalse(md.dataDefinitionIgnoredInTransactions());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getProcedures(null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getProcedureColumns(null, null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getColumnPrivileges(null, null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getTablePrivileges(null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getBestRowIdentifier(null, null, null, 0, false));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getVersionColumns(null, null, null));
        Assertions.assertNotNull(md.getPrimaryKeys(null, null, "T"));
        Assertions.assertNotNull(md.getImportedKeys(null, null, "T"));
        Assertions.assertNotNull(md.getExportedKeys(null, null, "T"));
        Assertions.assertNotNull(md.getCrossReference(null, null, "P", null, null, "F"));
        Assertions.assertNotNull(md.getIndexInfo(null, null, "T", false, false));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> md.supportsResultSetType(0));
        Assertions.assertFalse(md.supportsResultSetConcurrency(0, 0));
        Assertions.assertTrue(md.ownUpdatesAreVisible(0));
        Assertions.assertTrue(md.ownDeletesAreVisible(0));
        Assertions.assertTrue(md.ownInsertsAreVisible(0));
        Assertions.assertTrue(md.othersUpdatesAreVisible(0));
        Assertions.assertTrue(md.othersDeletesAreVisible(0));
        Assertions.assertTrue(md.othersInsertsAreVisible(0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> md.updatesAreDetected(0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> md.deletesAreDetected(0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> md.insertsAreDetected(0));
        Assertions.assertFalse(md.supportsBatchUpdates());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getUDTs(null, null, null, null));
        Assertions.assertNotNull(md.getConnection());
        Assertions.assertFalse(md.supportsSavepoints());
        Assertions.assertFalse(md.supportsNamedParameters());
        Assertions.assertFalse(md.supportsMultipleOpenResults());
        Assertions.assertFalse(md.supportsGetGeneratedKeys());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getSuperTypes(null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getSuperTables(null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getAttributes(null, null, null, null));
        Assertions.assertTrue(md.supportsResultSetHoldability(ResultSet.CLOSE_CURSORS_AT_COMMIT));
        Assertions.assertFalse(md.supportsResultSetHoldability(ResultSet.HOLD_CURSORS_OVER_COMMIT));
        Assertions.assertEquals(ResultSet.CLOSE_CURSORS_AT_COMMIT, md.getResultSetHoldability());
        Assertions.assertTrue(md.getDatabaseMajorVersion() > 0);
        Assertions.assertEquals(0, md.getDatabaseMinorVersion());
        Assertions.assertEquals(4, md.getJDBCMajorVersion());
        Assertions.assertEquals(0, md.getJDBCMinorVersion());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::getSQLStateType);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::locatorsUpdateCopy);
        Assertions.assertFalse(md.supportsStatementPooling());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::getRowIdLifetime);
        Assertions.assertTrue(md.getSchemas(null, null).next());
        Assertions.assertFalse(md.supportsStoredFunctionsUsingCallSyntax());
        Assertions.assertTrue(md.autoCommitFailureClosesAllResultSets());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, md::getClientInfoProperties);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getFunctions(null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getFunctionColumns(null, null, null, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.getPseudoColumns(null, null, null, null));
        Assertions.assertFalse(md.generatedKeyAlwaysReturned());
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> md.unwrap(Object.class));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> md.isWrapperFor(Object.class));

        // getTypeInfo returns DOUBLE, VARCHAR, BOOLEAN, DATE ordered by DATA_TYPE
        try (ResultSet types = md.getTypeInfo()) {
            java.util.List<String> names = new java.util.ArrayList<>();
            java.util.List<Integer> codes = new java.util.ArrayList<>();
            while (types.next()) {
                names.add(types.getString("TYPE_NAME"));
                codes.add(types.getInt("DATA_TYPE"));
                if ("VARCHAR".equals(types.getString("TYPE_NAME"))) {
                    Assertions.assertEquals("'", types.getString("LITERAL_PREFIX"));
                    Assertions.assertEquals(
                            DatabaseMetaData.typeSearchable, types.getInt("SEARCHABLE"));
                } else if ("DOUBLE".equals(types.getString("TYPE_NAME"))) {
                    Assertions.assertFalse(types.getBoolean("UNSIGNED_ATTRIBUTE"));
                    Assertions.assertEquals(
                            DatabaseMetaData.typePredBasic, types.getInt("SEARCHABLE"));
                }
            }
            Assertions.assertEquals(java.util.List.of("DOUBLE", "VARCHAR", "BOOLEAN", "DATE"), names);
            Assertions.assertEquals(
                    java.util.List.of(
                            java.sql.Types.DOUBLE,
                            java.sql.Types.VARCHAR,
                            java.sql.Types.BOOLEAN,
                            java.sql.Types.DATE),
                    codes);
        }
    }

    private static void exerciseResultSetMetaData(ResultSetMetaData rsmd) throws SQLException {
        Assertions.assertTrue(rsmd.getColumnCount() >= 1);
        Assertions.assertNotNull(rsmd.getColumnLabel(1));
        Assertions.assertNotNull(rsmd.getColumnName(1));
        Assertions.assertNull(rsmd.getCatalogName(1));
        Assertions.assertNotNull(rsmd.getColumnClassName(1));
        Assertions.assertEquals(0, rsmd.getColumnDisplaySize(1));
        Assertions.assertNotNull(rsmd.getColumnTypeName(1));
        Assertions.assertEquals(0, rsmd.getPrecision(1));
        Assertions.assertEquals(0, rsmd.getScale(1));
        Assertions.assertNull(rsmd.getSchemaName(1));
        Assertions.assertNull(rsmd.getTableName(1));
        Assertions.assertFalse(rsmd.isAutoIncrement(1));
        Assertions.assertFalse(rsmd.isCaseSensitive(1));
        Assertions.assertFalse(rsmd.isCurrency(1));
        Assertions.assertFalse(rsmd.isDefinitelyWritable(1));
        Assertions.assertEquals(0, rsmd.isNullable(1));
        Assertions.assertFalse(rsmd.isReadOnly(1));
        Assertions.assertFalse(rsmd.isSearchable(1));
        Assertions.assertFalse(rsmd.isSigned(1));
        Assertions.assertFalse(rsmd.isWritable(1));
        Assertions.assertFalse(rsmd.isWrapperFor(Object.class));
        Assertions.assertNull(rsmd.unwrap(Object.class));
    }

    @Test
    void testAllMetaDataOnRichWorkbook(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("rich.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Rich");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("B");
            h.createCell(1).setCellValue("S");
            h.createCell(2).setCellValue("D");
            h.createCell(3).setCellValue("N");
            h.createCell(4).setCellValue("BL");
            h.createCell(5).setCellValue("FSTR");
            h.createCell(6).setCellValue("FNUM");
            h.createCell(7).setCellValue("S"); // duplicate

            CellStyle ds = wb.createCellStyle();
            ds.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r = s.createRow(1);
            r.createCell(0).setCellValue(true);
            r.createCell(1).setCellValue("hello");
            Cell dc = r.createCell(2);
            dc.setCellValue(Date.valueOf(LocalDate.of(2026, 4, 1)));
            dc.setCellStyle(ds);
            r.createCell(3).setCellValue(3.14);
            r.createCell(4).setBlank();
            r.createCell(5).setCellFormula("\"hi\"");
            r.createCell(6).setCellFormula("1+2");
            // col 7 intentionally null

            wb.createSheet("!Hidden");

            Sheet emptyHdr = wb.createSheet("OnlyHeader");
            emptyHdr.createRow(0).createCell(0).setCellValue("COL");

            wb.createSheet("NoHeader");

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection conn = DriverManager.getConnection(url)) {
            DatabaseMetaData md = conn.getMetaData();
            exerciseAllDatabaseMetaDataMethods(md);

            Assertions.assertTrue(md.getTables(null, "rich", "%", new String[] {"TABLE"}).next());
            Assertions.assertFalse(md.getTables(null, "nomatch", "%", new String[] {"TABLE"}).next());
            Assertions.assertFalse(md.getTables(null, null, "%", new String[] {"VIEW"}).next());
            Assertions.assertTrue(md.getColumns(null, "rich", "Rich", "%").next());
            Assertions.assertTrue(md.getColumns(null, "rich", "OnlyHeader", "%").next());
            Assertions.assertFalse(md.getColumns(null, "nomatch", "Rich", "%").next());
            Assertions.assertThrows(SQLException.class,
                    () -> md.getColumns(null, "rich", "NoHeader", "%"));

            try (Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM Rich")) {
                exerciseResultSetMetaData(rs.getMetaData());
            }
            try (Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM OnlyHeader")) {
                Assertions.assertEquals(Types.VARCHAR, rs.getMetaData().getColumnType(1));
            }
        }

        // Streaming metadata
        try (Connection conn = DriverManager.getConnection(url + "?readStreaming=true")) {
            DatabaseMetaData md = conn.getMetaData();
            exerciseAllDatabaseMetaDataMethods(md);

            Assertions.assertTrue(md.getTables(null, "rich", "%", new String[] {"TABLE"}).next());
            Assertions.assertFalse(md.getTables(null, "nomatch", "%", new String[] {"TABLE"}).next());
            Assertions.assertFalse(md.getTables(null, null, "%", new String[] {"VIEW"}).next());
            Assertions.assertTrue(md.getColumns(null, "rich", "Rich", "%").next());
            Assertions.assertFalse(md.getColumns(null, "nomatch", "Rich", "%").next());
            Assertions.assertThrows(SQLException.class,
                    () -> md.getColumns(null, "rich", "NoHeader", "%"));

            try (Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM Rich")) {
                exerciseResultSetMetaData(rs.getMetaData());
            }
            try (Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM OnlyHeader")) {
                Assertions.assertEquals(Types.VARCHAR, rs.getMetaData().getColumnType(1));
            }
        }

        // StreamingResultSetMetaData null guards
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("S");
            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new XlsStreamingResultSetMetaData(null, null, 1, 0));
            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new XlsStreamingResultSetMetaData(s, null, 1, 0));
        }

        // Error cell type in metadata scan
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet errSheet = wb.createSheet("Err");
            errSheet.createRow(0).createCell(0).setCellValue("E");
            errSheet.createRow(1).createCell(0).setCellErrorValue((byte) 7);
            Assertions.assertThrows(RuntimeException.class,
                    () -> new XlsResultSet(wb, errSheet, 1, 0));
        }
        try (Workbook wb = new XSSFWorkbook()) {
            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new XlsResultSetMetaData(null, null, 1, 0));
            Sheet empty = wb.createSheet("Empty");
            Assertions.assertThrows(SQLException.class,
                    () -> new XlsResultSetMetaData(empty, null, 1, 0));
        }
    }
}
