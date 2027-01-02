package com.sqlsheet.parser;

import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;

import java.sql.SQLException;

class SqlSheetParserTest {

    @Test
    void parseSelectCreateInsertDrop() throws SQLException {
        SqlSheetParser parser = new SqlSheetParser();

        SelectStarStatement sel = (SelectStarStatement) parser.parse("SELECT * from konven");
        Assertions.assertEquals("konven", sel.getTable());

        SelectStarStatement quotedSel =
                (SelectStarStatement) parser.parse("SELECT * FROM \"My Sheet Name\"");
        Assertions.assertEquals("My Sheet Name", quotedSel.getTable());

        CreateTableStatement ct = (CreateTableStatement) parser.parse(
                "CREATE TABLE \"very_long_table_name_that_exceeds_thirty_one_characters\" (COL_A INT, COL_B VARCHAR)");
        Assertions.assertEquals(31, ct.getTable().length());
        Assertions.assertEquals("COL A", ct.getColumns().get(0));
        Assertions.assertEquals("COL B", ct.getColumns().get(1));
        Assertions.assertEquals("INT", ct.getTypes().get(0));
        Assertions.assertThrows(UnsupportedOperationException.class,
                () -> ct.getColumns().add("X"));

        InsertIntoStatement ins = (InsertIntoStatement) parser.parse(
                "INSERT INTO konven (A_B, C, D, E, F) VALUES ('txt', 1.5, 42, NULL, ?)");
        Assertions.assertEquals("konven", ins.getTable());
        Assertions.assertEquals("A B", ins.getColumns().get(0));
        Assertions.assertEquals("txt", ins.getValues().get(0));
        Assertions.assertEquals(1.5, ins.getValues().get(1));
        Assertions.assertEquals(42L, ins.getValues().get(2));
        Assertions.assertNull(ins.getValues().get(3));
        Assertions.assertSame(JdbcParameter.INSTANCE, ins.getValues().get(4));
        Assertions.assertThrows(UnsupportedOperationException.class,
                () -> ins.getValues().add("X"));

        DropTableStatement drop = (DropTableStatement) parser.parse("DROP TABLE konven");
        Assertions.assertEquals("konven", drop.getTable());
    }

    @Test
    void parseRejectsUnsupportedSql() throws SQLException {
        SqlSheetParser parser = new SqlSheetParser();

        Assertions.assertThrows(SQLException.class, () -> parser.parse(null));
        Assertions.assertThrows(SQLException.class, () -> parser.parse("   "));
        Assertions.assertThrows(SQLException.class, () -> parser.parse("NOT SQL AT ALL"));
        Assertions.assertThrows(SQLException.class, () -> parser.parse("SELECT SUM(*) FROM T"));
        Assertions.assertThrows(SQLException.class, () -> parser.parse("SELECT DISTINCT ON (A) A FROM T"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT B FROM T GROUP BY A"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT COUNT(*) FROM T HAVING A > 1"));
        Assertions.assertThrows(SQLException.class, () -> parser.parse("SELECT * FROM (SELECT * FROM T)"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("INSERT INTO T (A) VALUES (1 + 2)"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("INSERT INTO T (A) (SELECT A FROM S UNION SELECT A FROM U)"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("ALTER TABLE T ADD PRIMARY KEY (B)"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("ALTER TABLE T DROP PRIMARY KEY"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("TRUNCATE TABLE T CASCADE"));
        AlterTableStatement alter =
                (AlterTableStatement) parser.parse("ALTER TABLE T ADD COLUMN B VARCHAR(20)");
        Assertions.assertEquals("T", alter.getTable());
        Assertions.assertEquals(java.util.List.of("B"), alter.getColumns());
        Assertions.assertEquals(java.util.List.of("VARCHAR (20)"), alter.getTypes());
        Assertions.assertFalse(alter.isIfExists());
    }
}
