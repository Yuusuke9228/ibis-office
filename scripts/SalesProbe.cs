// SPDX-License-Identifier: AGPL-3.0-only
// Run in an x64 process with Excel and the x64 ACE provider.
using System;
using System.IO;
class SalesProbe {
    [STAThread] static void Main(string[] args) {
        var dir = Path.GetFullPath(args[0]);
        var input = Path.Combine(dir, "sales252.xlsx");
        var output = Path.Combine(dir, "salesOut252.xlsx");
        if (File.Exists(output) || File.Exists(input)) throw new IOException("Output exists");
        dynamic x = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        if (x.Visible || x.Workbooks.Count != 0) throw new Exception("Expected isolated Excel");
        dynamic b = null, c = null;
        try {
            b = x.Workbooks.Add();
            dynamic s = b.Worksheets[1];
            s.Name = "Data";
            s.Range["A1:B4"].Value2 = new object[,] {
                {"Team", "Amount"}, {"North", 6}, {"South", 9}, {"North", 10}
            };
            b.SaveAs(input, 51);
            b.Close(false);
            b = x.Workbooks.Add();
            s = b.Worksheets[1];
            c = Activator.CreateInstance(Type.GetTypeFromProgID("ADODB.Connection"));
            c.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + input + ";Extended Properties=\"Excel 12.0 Xml;HDR=YES;IMEX=1\";");
            dynamic rs = c.Execute("SELECT Team, SUM(Amount) AS Total FROM [Data$] GROUP BY Team ORDER BY Team");
            Console.WriteLine("Excel " + x.Version + " build " + x.Build);
            Console.WriteLine(rs.Fields[0].Value + " " + rs.Fields[1].Value);
            int count = s.Range["B2"].CopyFromRecordset(rs);
            if (count != 2 || s.Range["C2"].Value2 != 16 || s.Range["C3"].Value2 != 9 || !rs.EOF) throw new Exception("Mismatch");
            b.SaveAs(output, 51);
            Console.WriteLine("PASS CopyFromRecordset");
        } catch(Exception e) { Console.WriteLine(e.Message); Environment.ExitCode=1; }
        finally {
            if(c!=null && c.State!=0) c.Close();
            if(b!=null) b.Close(false);
            if(x.Workbooks.Count==0) x.Quit();
        }
    }
}
