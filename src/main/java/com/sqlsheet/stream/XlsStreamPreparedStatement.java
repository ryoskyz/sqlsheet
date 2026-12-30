/*
 * Copyright 2012 sqlsheet.googlecode.com
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet.stream;

import com.sqlsheet.XlsStatement;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import org.apache.poi.ss.usermodel.Sheet;

import java.io.IOException;
import java.io.InputStream;
import java.io.Reader;
import java.math.BigDecimal;
import java.net.URL;
import java.sql.Array;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.Date;
import java.sql.NClob;
import java.sql.ParameterMetaData;
import java.sql.PreparedStatement;
import java.sql.Ref;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.RowId;
import java.sql.SQLException;
import java.sql.SQLXML;
import java.sql.Time;
import java.sql.Timestamp;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.List;

/**
 * SqlSheet implementation of java.sql.PreparedStatement which uses steaming over XLS
 *
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsStreamPreparedStatement extends XlsStreamStatement implements PreparedStatement {

    private static final int MAX_CHAR_STREAM_LENGTH = 10 * 1024 * 1024;
    private final ParsedStatement statement;
    private final List<Object> parameters = new ArrayList<>();
    private boolean closeOnCompletion;

    private final XlsStreamingResultSetMetaData metadata;

    /** Creates a streaming prepared statement for the given SQL string and sheet offsets. */
    public XlsStreamPreparedStatement(XlsStreamConnection conn, String sql, int firstSheetRowOffset,
            int firstSheetColOffset) throws SQLException {
        super(conn);
        this.statement = super.parse(sql);

        if (this.statement instanceof SelectStarStatement) {
            String tableName = ((SelectStarStatement) this.statement).getTable();
            Sheet sheet = XlsStatement.getSheetNamed(conn.workbook, tableName);
            XlsStreamResultSet metaRs =
                    new XlsStreamResultSet(sheet, firstSheetRowOffset, firstSheetColOffset);
            metadata = (XlsStreamingResultSetMetaData) metaRs.getMetaData();
        } else {
            metadata = null;
        }
    }

    @Override
    public void addBatch() throws SQLException {
        throw nyi();
    }

    @Override
    public void clearParameters() throws SQLException {
        parameters.clear();
    }

    @Override
    public boolean execute() throws SQLException {
        ResultSet rs = executeQuery();
        if (closeOnCompletion) {
            rs.close();
        }
        return true;
    }

    @Override
    public int executeUpdate() throws SQLException {
        ResultSet rs = executeQuery();
        if (closeOnCompletion) {
            rs.close();
        }
        return -1;
    }

    @Override
    public ResultSet executeQuery() throws SQLException {
        if (statement == null) {
            throw new IllegalStateException("null statement");
        }
        if (statement instanceof SelectStarStatement) {
            return super.doSelect((SelectStarStatement) statement);
        }
        throw new IllegalStateException(
                "Execute Query Exception: " + statement.getClass().getName());
    }

    private void setParameter(int p, Object val) throws SQLException {
        if (p < 1) {
            throw new SQLException("Parameter index must be >= 1: " + p);
        }
        int p1 = p - 1;
        while (parameters.size() <= p1) {
            parameters.add(null);
        }
        parameters.set(p1, val);
    }

    @Override
    public void setBigDecimal(int arg0, BigDecimal arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setBoolean(int arg0, boolean arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setByte(int arg0, byte arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setDate(int arg0, Date arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setDouble(int arg0, double arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setFloat(int arg0, float arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setInt(int arg0, int arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setLong(int arg0, long arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setNull(int arg0, int arg1) throws SQLException {
        setParameter(arg0, null);
    }

    @Override
    public void setNull(int arg0, int arg1, String arg2) throws SQLException {
        setParameter(arg0, null);
    }

    @Override
    public void setShort(int arg0, short arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setString(int arg0, String arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setTime(int arg0, Time arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setTimestamp(int arg0, Timestamp arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    public void setCharacterStream(int parameterIndex, Reader reader, int length)
            throws SQLException {
        if (reader == null) {
            setParameter(parameterIndex, null);
            return;
        }
        if (length < 0 || length > MAX_CHAR_STREAM_LENGTH) {
            throw new SQLException("Invalid character stream length: " + length);
        }
        char[] buff = new char[length];
        int totalRead = 0;
        try {
            while (totalRead < length) {
                int read = reader.read(buff, totalRead, length - totalRead);
                if (read < 0) {
                    throw new IOException("Not all bytes have been read.");
                }
                totalRead += read;
            }
            setString(parameterIndex, new String(buff));
        } catch (IOException e) {
            throw new SQLException(e.getMessage(), e);
        }
    }

    @Override
    public void setObject(int arg0, Object arg1) throws SQLException {
        // REVIEW really just passing the buck here if the send us something
        // weird
        setParameter(arg0, arg1);
    }

    @Override
    public void setTimestamp(int arg0, Timestamp arg1, Calendar arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setTime(int arg0, Time arg1, Calendar arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setArray(int arg0, Array arg1) throws SQLException {
        throw nyi();
    }

    @Override
    public void setAsciiStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setDate(int arg0, Date arg1, Calendar arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBytes(int arg0, byte[] arg1) throws SQLException {
        throw nyi();
    }

    @Override
    public void setClob(int arg0, Clob arg1) throws SQLException {
        throw nyi();
    }

    @Override
    public void setObject(int arg0, Object arg1, int arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setObject(int arg0, Object arg1, int arg2, int arg3) throws SQLException {
        throw nyi();
    }

    @Override
    public void setAsciiStream(int parameterIndex, InputStream x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBinaryStream(int parameterIndex, InputStream x, long length)
            throws SQLException {
        throw nyi();
    }

    @Override
    public void setCharacterStream(int parameterIndex, Reader reader, long length)
            throws SQLException {
        throw nyi();
    }

    @Override
    public void setAsciiStream(int parameterIndex, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBinaryStream(int parameterIndex, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void setCharacterStream(int parameterIndex, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void setNCharacterStream(int parameterIndex, Reader value) throws SQLException {
        throw nyi();
    }

    @Override
    public void setClob(int parameterIndex, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBlob(int parameterIndex, InputStream inputStream) throws SQLException {
        throw nyi();
    }

    @Override
    public void setNClob(int parameterIndex, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void setRef(int arg0, Ref arg1) throws SQLException {
        throw nyi();
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        return metadata;
    }

    @Override
    public ParameterMetaData getParameterMetaData() throws SQLException {
        throw nyi();
    }

    @Override
    public void setRowId(int parameterIndex, RowId x) throws SQLException {
        throw nyi();
    }

    @Override
    public void setNString(int parameterIndex, String value) throws SQLException {
        throw nyi();
    }

    @Override
    public void setNCharacterStream(int parameterIndex, Reader value, long length)
            throws SQLException {
        throw nyi();
    }

    @Override
    public void setNClob(int parameterIndex, NClob value) throws SQLException {
        throw nyi();
    }

    @Override
    public void setClob(int parameterIndex, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBlob(int parameterIndex, InputStream inputStream, long length)
            throws SQLException {
        throw nyi();
    }

    @Override
    public void setNClob(int parameterIndex, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void setSQLXML(int parameterIndex, SQLXML xmlObject) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBinaryStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void setBlob(int arg0, Blob arg1) throws SQLException {
        throw nyi();
    }

    @Override
    public void setURL(int arg0, URL arg1) throws SQLException {
        throw nyi();
    }

    @Deprecated
    @Override
    public void setUnicodeStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw nyi();
    }

    @Override
    public void closeOnCompletion() throws SQLException {
        closeOnCompletion = true;
    }

    @Override
    public boolean isCloseOnCompletion() throws SQLException {
        return closeOnCompletion;
    }
}
