package com.sqlsheet;

import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
import java.sql.Date;
import java.sql.SQLException;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.LocalDate;

class ResultSetImplTest {

    @Test
    void testAllTypedGettersNavigationAndValidation() throws SQLException {
        Assertions.assertThrows(SQLException.class, () -> new ResultSetImpl(new Object[]{"onlyName"}));
        Assertions.assertThrows(SQLException.class, () -> new ResultSetImpl(new Object[]{123, String.class}));

        ResultSetImpl rs = new ResultSetImpl(
                new Object[]{"S", String.class},
                new Object[]{"B", Boolean.class},
                new Object[]{"BY", Byte.class},
                new Object[]{"SH", Short.class},
                new Object[]{"I", Integer.class},
                new Object[]{"L", Long.class},
                new Object[]{"F", Float.class},
                new Object[]{"D", Double.class},
                new Object[]{"BD", BigDecimal.class},
                new Object[]{"DT", Date.class},
                new Object[]{"TM", Time.class},
                new Object[]{"TS", Timestamp.class});

        Date dt = Date.valueOf(LocalDate.of(2026, 5, 1));
        Time tm = Time.valueOf("10:20:30");
        Timestamp ts = Timestamp.valueOf("2026-05-01 10:20:30");
        BigDecimal bd = new BigDecimal("12.34");

        Assertions.assertThrows(SQLException.class, () -> rs.addRow("wrongLen"));
        Assertions.assertThrows(SQLException.class,
                () -> rs.addRow(123, true, (byte) 1, (short) 2, 3, 4L, 5f, 6d, bd, dt, tm, ts));

        rs.addRow("hello", true, (byte) 1, (short) 2, 3, 4L, 5.5f, 6.5d, bd, dt, tm, ts);
        rs.addRow(null, false, (byte) 0, (short) 0, 0, 0L, 0f, 0d, null, null, null, null);

        Assertions.assertTrue(rs.isBeforeFirst());
        Assertions.assertFalse(rs.isAfterLast());
        Assertions.assertTrue(rs.next());
        Assertions.assertTrue(rs.isFirst());
        Assertions.assertFalse(rs.isLast());
        Assertions.assertEquals(0, rs.getRow());

        Assertions.assertEquals("hello", rs.getString(1));
        Assertions.assertEquals("hello", rs.getString("S"));
        Assertions.assertFalse(rs.wasNull());
        Assertions.assertTrue(rs.getBoolean(2));
        Assertions.assertTrue(rs.getBoolean("B"));
        Assertions.assertEquals((byte) 1, rs.getByte(3));
        Assertions.assertEquals((byte) 1, rs.getByte("BY"));
        Assertions.assertEquals((short) 2, rs.getShort(4));
        Assertions.assertEquals((short) 2, rs.getShort("SH"));
        Assertions.assertEquals(3, rs.getInt(5));
        Assertions.assertEquals(3, rs.getInt("I"));
        Assertions.assertEquals(4L, rs.getLong(6));
        Assertions.assertEquals(4L, rs.getLong("L"));
        Assertions.assertEquals(5.5f, rs.getFloat(7));
        Assertions.assertEquals(5.5f, rs.getFloat("F"));
        Assertions.assertEquals(6.5d, rs.getDouble(8));
        Assertions.assertEquals(6.5d, rs.getDouble("D"));
        Assertions.assertEquals(bd, rs.getBigDecimal(9));
        Assertions.assertEquals(bd, rs.getBigDecimal("BD"));
        Assertions.assertEquals(bd, rs.getBigDecimal(9, 2));
        Assertions.assertEquals(bd, rs.getBigDecimal("BD", 2));
        Assertions.assertEquals(dt, rs.getDate(10));
        Assertions.assertEquals(dt, rs.getDate("DT"));
        Assertions.assertEquals(tm, rs.getTime(11));
        Assertions.assertEquals(tm, rs.getTime("TM"));
        Assertions.assertEquals(ts, rs.getTimestamp(12));
        Assertions.assertEquals(ts, rs.getTimestamp("TS"));
        Assertions.assertEquals("hello", rs.getObject(1));
        Assertions.assertEquals("hello", rs.getObject("S"));
        Assertions.assertEquals(1, rs.findColumn("S"));

        // Type mismatches and missing columns
        Assertions.assertThrows(SQLException.class, () -> rs.getString(2));
        Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getByte(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getShort(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getInt(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getLong(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getFloat(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getDate(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getTime(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getTimestamp(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getString(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getString("MISSING"));
        Assertions.assertThrows(SQLException.class, () -> rs.findColumn("MISSING"));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject("MISSING"));

        // Exact out-of-bounds boundary checks (columnIndex == columnCount + 1) to kill < vs <= mutations
        final int pastEnd = 13;
        Assertions.assertThrows(SQLException.class, () -> rs.getString(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getByte(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getShort(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getInt(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getLong(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getFloat(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getDate(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getTime(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getTimestamp(pastEnd));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject(pastEnd));

        // Navigation including exact lower/upper boundary checks (row == -1, 0, size - 1, size)
        Assertions.assertTrue(rs.next());
        Assertions.assertTrue(rs.isLast());
        Assertions.assertNull(rs.getString(1));
        Assertions.assertTrue(rs.wasNull());
        Assertions.assertFalse(rs.next());
        Assertions.assertTrue(rs.previous());
        Assertions.assertEquals(0, rs.getRow());
        Assertions.assertFalse(rs.previous());
        Assertions.assertTrue(rs.first());
        Assertions.assertTrue(rs.last());
        Assertions.assertEquals(1, rs.getRow());
        Assertions.assertFalse(rs.absolute(-1));
        Assertions.assertTrue(rs.absolute(0));
        Assertions.assertTrue(rs.absolute(1));
        Assertions.assertFalse(rs.absolute(2));
        Assertions.assertTrue(rs.absolute(0));
        Assertions.assertFalse(rs.relative(-1));
        Assertions.assertTrue(rs.relative(1));
        Assertions.assertTrue(rs.relative(1));
        Assertions.assertFalse(rs.relative(1));
        rs.beforeFirst();
        Assertions.assertTrue(rs.isBeforeFirst());
        rs.afterLast();
        Assertions.assertTrue(rs.isAfterLast());

        Assertions.assertFalse(rs.isClosed());
        rs.close();
        Assertions.assertTrue(rs.isClosed());
    }
}
