package com.sqlsheet.stream;

import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.eventusermodel.ReadOnlySharedStringsTable;
import org.apache.poi.xssf.eventusermodel.XSSFReader;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.xml.namespace.QName;
import javax.xml.stream.XMLEventFactory;
import javax.xml.stream.events.Attribute;
import java.io.FileOutputStream;
import java.io.StringReader;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;
import java.time.LocalDate;
import java.util.Collections;
import java.util.List;

class XlsStreamCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testStreamConnectionStatementPreparedStatementAndMetaData() throws Exception {
        String url = "jdbc:xls:classpath:/test.xlsx?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url)) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertFalse(conn.isClosed());
            Assertions.assertFalse(conn.getAutoCommit());
            Assertions.assertNull(conn.getCatalog());
            Assertions.assertEquals(Connection.TRANSACTION_NONE, conn.getTransactionIsolation());
            Assertions.assertNull(conn.getWarnings());
            Assertions.assertNull(conn.getTypeMap());
            conn.commit();
            conn.rollback();
            conn.clearWarnings();

            DatabaseMetaData md = conn.getMetaData();
            Assertions.assertEquals("Microsoft Excel", md.getDatabaseProductName());
            Assertions.assertEquals("2007", md.getDatabaseProductVersion());
            Assertions.assertEquals("SQLSheet", md.getDriverName());
            Assertions.assertFalse(md.allProceduresAreCallable());
            Assertions.assertTrue(md.allTablesAreSelectable());
            Assertions.assertSame(conn, md.getConnection());
            Assertions.assertTrue(md.getTables(null, null, "%", null).next());
            Assertions.assertTrue(md.getSchemas().next());
            Assertions.assertFalse(md.getCatalogs().next());
            Assertions.assertTrue(md.getTableTypes().next());
            Assertions.assertTrue(md.getColumns(null, null, "2009", "%").next());
            Assertions.assertTrue(md.supportsMinimumSQLGrammar());
            Assertions.assertFalse(md.supportsTransactions());
            Assertions.assertEquals(Connection.TRANSACTION_NONE,
                    md.getDefaultTransactionIsolation());
            Assertions.assertEquals(4, md.getJDBCMajorVersion());
            Assertions.assertEquals(0, md.getJDBCMinorVersion());
            Assertions.assertEquals(2007, md.getDatabaseMajorVersion());
            Assertions.assertEquals(0, md.getDatabaseMinorVersion());

            // XlsStreamPreparedStatement (previously threw guaranteed NPE!)
            try (PreparedStatement ps = conn.prepareStatement("SELECT * FROM \"2009\"")) {
                Assertions.assertNotNull(ps.getMetaData());
                Assertions.assertEquals(3, ps.getMetaData().getColumnCount());
                Assertions.assertEquals("java.lang.Double",
                        ps.getMetaData().getColumnClassName(1));
                ps.setNull(1, Types.VARCHAR);
                ps.setNull(2, Types.VARCHAR, "VARCHAR");
                ps.setCharacterStream(3, new StringReader("ok"), 2);
                ps.setCharacterStream(4, null, 0);
                Assertions.assertThrows(SQLException.class, () -> ps.setString(0, "bad"));
                Assertions.assertThrows(SQLException.class,
                        () -> ps.setCharacterStream(1, new StringReader("a"), -1));
                ps.clearParameters();
                ps.closeOnCompletion();
                Assertions.assertTrue(ps.isCloseOnCompletion());
                Assertions.assertTrue(ps.execute());
            }

            try (Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM \"2009\"")) {
                Assertions.assertFalse(stmt.isClosed());
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(11.0, rs.getDouble(1), 1e-9);
                Assertions.assertNotNull(rs.getString(1));
                Assertions.assertNotNull(rs.getString(2));
                Assertions.assertNotNull(rs.getDate(3));
                Assertions.assertNotNull(rs.getTimestamp(3));
                Assertions.assertEquals(11, rs.getInt(1));
                Assertions.assertEquals(11L, rs.getLong(1));
                Assertions.assertEquals((short) 11, rs.getShort(1));
                Assertions.assertEquals((byte) 11, rs.getByte(1));
                Assertions.assertEquals(11f, rs.getFloat(1));
                Assertions.assertNotNull(rs.getBigDecimal(1));
                Assertions.assertNotNull(rs.getBigDecimal(1, 2));
                Assertions.assertSame(stmt, rs.getStatement());
                Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, rs.getType());
                Assertions.assertEquals(ResultSet.FETCH_FORWARD, rs.getFetchDirection());
                Assertions.assertEquals(0, rs.getFetchSize());
                Assertions.assertFalse(rs.previous());
                stmt.close();
                Assertions.assertTrue(stmt.isClosed());
            }
        }
    }

    @Test
    void testStreamFormulaThrowsNyiAndIteratorEdgeCases(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("with spaces.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Data");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("N");
            h.createCell(1).setCellValue("F");
            Row r = s.createRow(1);
            r.createCell(0).setCellValue(5);
            r.createCell(1).setCellFormula("A2*2");
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }

        // URL with spaces (%20) now works in XlsxSheetIterator too
        XlsxSheetIterator it = new XlsxSheetIterator(xlsx.toUri().toURL(), "Data");
        Assertions.assertEquals(2, it.getColumns().size());
        it.onClose();

        Assertions.assertThrows(SQLException.class,
                () -> new XlsxSheetIterator(xlsx.toUri().toURL(), "NoSuchSheet"));

        // Verify streaming ResultSet throws SQLFeatureNotSupportedException on formula cell
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getDouble(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBigDecimal(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getDate(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBoolean(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getByte(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getFloat(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getInt(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getLong(2));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getShort(2));
        }

        // CellValueHolder coverage
        AbstractXlsSheetIterator.CellValueHolder holder =
                new AbstractXlsSheetIterator.CellValueHolder();
        Assertions.assertEquals(Object.class, holder.getType());
        holder.stringValue = "s";
        Assertions.assertEquals(String.class, holder.getType());
        holder.doubleValue = 1.0;
        Assertions.assertEquals(Double.class, holder.getType());
        holder.dateValue = Date.valueOf(LocalDate.of(2026, 1, 1));
        Assertions.assertEquals(Date.class, holder.getType());
        Assertions.assertTrue(holder.toString().contains("stringValue='s'"));
    }

    @Test
    void testXlsxEventHandlerAllDataTypes(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("handler.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S1").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        XlsxSheetIterator xit = new XlsxSheetIterator(xlsx.toUri().toURL(), "S1");
        try (OPCPackage pkg = OPCPackage.open(xlsx.toFile(), PackageAccess.READ)) {
            XSSFReader reader = new XSSFReader(pkg);
            StylesTable styles = reader.getStylesTable();
            ReadOnlySharedStringsTable sst = new ReadOnlySharedStringsTable(pkg);
            XlsxSheetIterator.XSSFSheetEventHandler handler =
                    xit.new XSSFSheetEventHandler(styles, sst);
            XMLEventFactory ef = XMLEventFactory.newInstance();
            String[] types = {"b", "b", "e", "str", "inlineStr", "s"};
            String[] vals = {"0", "1", "#DIV/0!", "SUM(A1)", "inline", "notANum"};
            for (int i = 0; i < types.length; i++) {
                List<Attribute> attrs = List.of(
                        ef.createAttribute(new QName("r"), "A1"),
                        ef.createAttribute(new QName("t"), types[i]));
                handler.startElement(ef.createStartElement(new QName("c"), attrs.iterator(), null));
                handler.startElement(ef.createStartElement(new QName("v"),
                        Collections.emptyIterator(), null));
                handler.characters(vals[i].toCharArray());
                handler.endElement(ef.createEndElement(new QName("v"), null));
            }
            // Cell without 'r' attribute & empty BOOL
            List<Attribute> boolAttr = List.of(ef.createAttribute(new QName("t"), "b"));
            handler.startElement(ef.createStartElement(new QName("c"), boolAttr.iterator(), null));
            handler.startElement(ef.createStartElement(new QName("v"),
                    Collections.emptyIterator(), null));
            handler.endElement(ef.createEndElement(new QName("v"), null));
            handler.endElement(ef.createEndElement(new QName("row"), null));
        } finally {
            xit.onClose();
            xit.onClose(); // idempotent close
        }
        Assertions.assertTrue(xit.getColumns().size() >= 1);
    }
}
