// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
using System;
class SqlExcelProbe {
    static dynamic Create(string name) {
        return Activator.CreateInstance(Type.GetTypeFromProgID(name));
    }
    static void Metadata(dynamic field) {
        Console.WriteLine("META " + field.Name + " " + field.Type + " " + field.DefinedSize + " " +
            field.Precision + " " + field.NumericScale + " " + field.ActualSize);
    }
    [STAThread] static void Main() {
        string pipe = Environment.GetEnvironmentVariable("IBIS_LOCALDB_PIPE");
        string driver = Environment.GetEnvironmentVariable("IBIS_SQLSERVER_DRIVER");
        if (!pipe.StartsWith(@"np:\\.\pipe\LOCALDB#", StringComparison.OrdinalIgnoreCase)
            || pipe.Contains(";") || (driver != "SQL Server" && driver != "ODBC Driver 17 for SQL Server"))
            throw new ArgumentException("Expected local SQL Server fixture");
        dynamic c = Create("ADODB.Connection");
        c.Open("Provider=MSDASQL;Driver={"+driver+"};Server="+pipe+";Database=tempdb;Trusted_Connection=Yes;");
        try {
            dynamic types = c.Execute("SELECT CAST(0x007F80FF AS VARBINARY(10)) AS RawData, CAST(NULL AS VARBINARY(10)) AS Absent, CAST(1 AS BIT) AS Flag, CAST(1234.5678 AS DECIMAL(19,4)) AS Price, CAST('20240301 12:00:00' AS DATETIME) AS Stamp, CAST('20240301' AS DATE) AS DayVal, CAST(12 AS SMALLINT) AS SmallVal, CAST(252 AS TINYINT) AS TinyVal, CAST(3.25 AS REAL) AS Rate, CAST(0x AS VARBINARY(10)) AS EmptyData");
            for (int k=0; k<types.Fields.Count; ++k) {
                Metadata(types.Fields[k]);
                object value = types.Fields[k].Value;
                Console.WriteLine(types.Fields[k].Name+" "+types.Fields[k].Type+" "+value.GetType().Name+" "+(value is byte[] ? BitConverter.ToString((byte[])value) : value.ToString()));
            }
            int[] fieldTypes = {204,204,11,131,135,driver=="SQL Server" ? 202 : 133,2,17,4,204};
            for(int k=0; k<fieldTypes.Length; ++k)
                if((int)types.Fields[k].Type!=fieldTypes[k]) throw new Exception("ADO field type "+k);
            if(BitConverter.ToString((byte[])types.Fields[0].Value)!="00-7F-80-FF"
                || !(types.Fields[1].Value is DBNull) || !((bool)types.Fields[2].Value)
                || (decimal)types.Fields[3].Value!=1234.5678m || ((DateTime)types.Fields[4].Value).ToOADate()!=45352.5
                || ((byte[])types.Fields[9].Value).Length!=0) throw new Exception("ADO typed values");
            types.Close();
            dynamic extra=c.Execute("SELECT CAST('00112233-4455-6677-8899-aabbccddeeff' AS uniqueidentifier) AS GuidVal,CAST(-123.4567 AS money) AS Cash,CAST('12:34:56.123' AS time(3)) AS ClockVal,CAST('2024-03-01T12:34:56+09:00' AS datetimeoffset(0)) AS Zoned,CAST('<e/>' AS xml) AS Doc,CAST('2024-03-01T12:34:56.125' AS datetime2(3)) AS NewDate");
            for(int k=0;k<extra.Fields.Count;++k) {
                Metadata(extra.Fields[k]);
                object v=extra.Fields[k].Value;
                Console.WriteLine(extra.Fields[k].Name+" "+extra.Fields[k].Type+" "+v.GetType().Name+" "+(v is byte[] ? BitConverter.ToString((byte[])v) : v.ToString()));
            }
            int[] providerTypes = driver=="SQL Server" ? new[]{72,6,202,202,203,202} : new[]{72,6,128,128,205,135};
            for(int k=0;k<providerTypes.Length;++k)
                if((int)extra.Fields[k].Type!=providerTypes[k]) throw new Exception("Provider type "+k);
            if ((string)extra.Fields[0].Value!="{00112233-4455-6677-8899-AABBCCDDEEFF}" || (decimal)extra.Fields[1].Value!=-123.4567m)
                throw new Exception("GUID or currency");
            extra.Close();
            c.BeginTrans();
            object count;
            c.Execute("CREATE TABLE #Sales (Team VARCHAR(16), Amount INT)",out count,128);
            c.Execute("INSERT INTO #Sales VALUES ('North',6),('South',9),('North',10)",out count,128);
            c.Execute("UPDATE #Sales SET Amount=Amount+2 WHERE Amount IN (6,10)",out count,128);
            dynamic x = Create("Excel.Application");
            if (x.Visible || x.Workbooks.Count != 0) throw new Exception("Expected isolated Excel");
            dynamic book = null;
            try {
                book = x.Workbooks.Add();
                dynamic typedRows = c.Execute("SELECT CAST(1 AS BIT), CAST(1234.5678 AS DECIMAL(19,4)), CAST('20240301 12:00:00' AS DATETIME), CAST(12 AS SMALLINT), CAST(252 AS TINYINT), CAST(3.25 AS REAL)");
                dynamic sheet = book.Worksheets[1];
                if(sheet.Range["A8"].CopyFromRecordset(typedRows)!=1 || sheet.Range["A8"].Value2!=true
                    || Math.Abs((double)sheet.Range["B8"].Value2-1234.5678)>0.0000001 || sheet.Range["C8"].Value2!=45352.5
                    || sheet.Range["D8"].Value2!=12 || sheet.Range["E8"].Value2!=252 || sheet.Range["F8"].Value2!=3.25)
                    throw new Exception("Typed worksheet output");
                typedRows.Close();
                Console.WriteLine("PASS Excel typed A8:F8");
                dynamic rs = c.Execute("WITH sales AS (SELECT Amount FROM #Sales WHERE Team='North') SELECT SUM(Amount)*2 FROM sales");
                dynamic cell = book.Worksheets[1].Range["B2"];
                if (cell.CopyFromRecordset(rs) != 1 || cell.Value2 != 40) throw new Exception("Excel result mismatch");
                rs.Close();
                rs = c.Execute("SELECT 40 AS Total; SELECT 32 AS Updated; SELECT 1 AS EmptyResult WHERE 1=0");
                if (book.Worksheets[1].Range["B3"].CopyFromRecordset(rs) != 1 || book.Worksheets[1].Range["B3"].Value2 != 40) throw new Exception("First result");
                dynamic second = rs.NextRecordset(out count);
                if (rs.State != 0 || book.Worksheets[1].Range["B4"].CopyFromRecordset(second) != 1 || book.Worksheets[1].Range["B4"].Value2 != 32) throw new Exception("Second result");
                dynamic third = second.NextRecordset(out count);
                if (!third.EOF || third.NextRecordset(out count) != null) throw new Exception("Empty result or end");
                Console.WriteLine("PASS NextRecordset 40 32 empty end");
                dynamic batch=c.Execute("UPDATE #Sales SET Amount=Amount WHERE Team='North'; SELECT 22 AS Value; SELECT 33 AS Value",out count,1);
                if (Convert.ToInt32(count)!=2 || batch.State!=0) throw new Exception("DML count/state");
                foreach (int expected in new[]{22,33}) {
                    batch=batch.NextRecordset(out count);
                    if (Convert.ToInt32(count)!=-1 || batch.State!=1 || batch.Fields[0].Value!=expected)
                        throw new Exception("DML continuation");
                }
                if (batch.NextRecordset(out count)!=null) throw new Exception("Expected end of batch");
                Console.WriteLine("PASS DML 2 closed 22 33 end");
                c.Execute("CREATE PROCEDURE #IbisOutput @n int, @amount int OUTPUT, @label nvarchar(32) OUTPUT, @raw varbinary(32) OUTPUT, @flag bit OUTPUT, @small smallint OUTPUT, @rate real OUTPUT, @day date OUTPUT, @id uniqueidentifier OUTPUT, @price decimal(19,4) OUTPUT AS BEGIN SET NOCOUNT ON; SELECT @n AS InputValue; SET @amount=@amount+@n; SET @label=N'North'; SET @raw=@raw+0x00FF; SET @flag=1-@flag; SET @small=@small+2; SET @rate=@rate*2; SET @day=DATEADD(day,1,@day); IF @id='00112233-4455-6677-8899-AABBCCDDEEFF' SET @id='11223344-5566-7788-99AA-BBCCDDEEFF00'; SET @price=@price+0.0001; RETURN 17; END",out count,128);
                dynamic cmd=Create("ADODB.Command");
                cmd.ActiveConnection=c;
                cmd.CommandType=4;
                cmd.CommandText="#IbisOutput";
                cmd.Parameters.Append(cmd.CreateParameter("ret",3,4));
                cmd.Parameters.Append(cmd.CreateParameter("n",3,1,4,7));
                cmd.Parameters.Append(cmd.CreateParameter("amount",3,3,4,35));
                cmd.Parameters.Append(cmd.CreateParameter("label",202,2,32));
                cmd.Parameters.Append(cmd.CreateParameter("raw",204,3,32,new byte[]{0,128}));
                cmd.Parameters.Append(cmd.CreateParameter("flag",11,3,1,false));
                cmd.Parameters.Append(cmd.CreateParameter("small",2,3,2,-12));
                cmd.Parameters.Append(cmd.CreateParameter("rate",4,3,4,3.25f));
                // The legacy driver rejects SQL_TYPE_DATE and exposes DATE as adVarWChar.
                bool legacy = driver == "SQL Server";
                if (legacy) cmd.Parameters.Append(cmd.CreateParameter("day",202,3,10,"2024-02-29"));
                else cmd.Parameters.Append(cmd.CreateParameter("day",133,3,6,new DateTime(2024,2,29)));
                cmd.Parameters.Append(cmd.CreateParameter("id",72,3,16,"{00112233-4455-6677-8899-AABBCCDDEEFF}"));
                dynamic price=cmd.CreateParameter("price",131,3,19);
                price.Precision=(byte)19;
                price.NumericScale=(byte)4;
                price.Value=1234.5678m;
                cmd.Parameters.Append(price);
                dynamic output=cmd.Execute();
                if(book.Worksheets[1].Range["B5"].CopyFromRecordset(output)!=1 || book.Worksheets[1].Range["B5"].Value2!=7) throw new Exception("Output row");
                while(output!=null) output=output.NextRecordset(out count);
                if(cmd.Parameters[0].Value!=17 || cmd.Parameters[2].Value!=42 || cmd.Parameters[3].Value!="North") throw new Exception("Output parameters");
                if(BitConverter.ToString((byte[])cmd.Parameters[4].Value)!="00-80-00-FF") throw new Exception("Binary output");
                if(!(bool)cmd.Parameters[5].Value || cmd.Parameters[6].Value != -10 || cmd.Parameters[7].Value != 6.5f) throw new Exception("Scalar output");
                if (legacy ? (string)cmd.Parameters[8].Value != "2024-03-01" : (DateTime)cmd.Parameters[8].Value != new DateTime(2024,3,1)) throw new Exception("Date output");
                if ((string)cmd.Parameters[9].Value!="{11223344-5566-7788-99AA-BBCCDDEEFF00}" || (decimal)cmd.Parameters[10].Value!=1234.5679m) throw new Exception("GUID or numeric output");
                Console.WriteLine("PASS GUID and decimal 1234.5679");
                Console.WriteLine("PASS output 7 17 42 North 00-80-00-FF True -10 6.5 2024-03-01");
                Console.WriteLine("PASS Excel "+x.Version+" build "+x.Build+" B2="+cell.Value2);
            } finally {
                if (book != null) book.Close(false);
                if (x.Workbooks.Count == 0) x.Quit();
            }
        } finally {
            c.RollbackTrans();
            c.Close();
        }
    }
}
