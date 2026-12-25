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
                Console.WriteLine("PASS Excel "+x.Version+" build "+x.Build+" B2="+cell.Value2);
            } finally {
                if (book != null) book.Close(false);
                if (x.Workbooks.Count == 0) x.Quit();
            }
            rs.Close();
        } finally {
            c.RollbackTrans();
            c.Close();
        }
    }
}
