// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
using System;
class SqlExcelProbe {
    static dynamic Create(string name) {
        return Activator.CreateInstance(Type.GetTypeFromProgID(name));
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
            c.BeginTrans();
            object count;
            c.Execute("CREATE TABLE #Sales (Team VARCHAR(16), Amount INT)",out count,128);
            c.Execute("INSERT INTO #Sales VALUES ('North',6),('South',9),('North',10)",out count,128);
            c.Execute("UPDATE #Sales SET Amount=Amount+2 WHERE Amount IN (6,10)",out count,128);
            dynamic rs = c.Execute("WITH sales AS (SELECT Amount FROM #Sales WHERE Team='North') SELECT SUM(Amount)*2 FROM sales");
            dynamic x = Create("Excel.Application");
            if (x.Visible || x.Workbooks.Count != 0) throw new Exception("Expected isolated Excel");
            dynamic book = null;
            try {
                book = x.Workbooks.Add();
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
                c.Execute("CREATE PROCEDURE #IbisOutput @n int, @amount int OUTPUT, @label nvarchar(32) OUTPUT AS BEGIN SET NOCOUNT ON; SELECT @n AS InputValue; SET @amount=@amount+@n; SET @label=N'North'; RETURN 17; END",out count,128);
                dynamic cmd=Create("ADODB.Command");
                cmd.ActiveConnection=c;
                cmd.CommandType=4;
                cmd.CommandText="#IbisOutput";
                cmd.Parameters.Append(cmd.CreateParameter("ret",3,4));
                cmd.Parameters.Append(cmd.CreateParameter("n",3,1,4,7));
                cmd.Parameters.Append(cmd.CreateParameter("amount",3,3,4,35));
                cmd.Parameters.Append(cmd.CreateParameter("label",202,2,32));
                dynamic output=cmd.Execute();
                if(book.Worksheets[1].Range["B5"].CopyFromRecordset(output)!=1 || book.Worksheets[1].Range["B5"].Value2!=7) throw new Exception("Output row");
                while(output!=null) output=output.NextRecordset(out count);
                if(cmd.Parameters[0].Value!=17 || cmd.Parameters[2].Value!=42 || cmd.Parameters[3].Value!="North") throw new Exception("Output parameters");
                Console.WriteLine("PASS output 7 17 42 North");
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
