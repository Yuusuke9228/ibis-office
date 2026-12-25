// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
using System;
using System.IO;
using System.Data.Odbc;
class OdbcSalesProbe {
    [STAThread] static void Main(string[] args) {
        var root = Path.GetFullPath(args[0]);
        if (root.IndexOfAny(new [] {';', '{', '}'}) >= 0) throw new IOException();
        var db = Path.Combine(root,"sales.accdb");
        var csv = Path.Combine(root,"sales.csv");
        if (File.Exists(db) || File.Exists(csv)) throw new IOException("Fixture exists");
        File.WriteAllText(csv, "Team,Amount\r\nNorth,6\r\nSouth,9\r\nNorth,10\r\n");
        // A dBASE III fixture with one character field and one numeric field.
        using (var writer = new BinaryWriter(new FileStream(Path.Combine(root,"sales.dbf"), FileMode.CreateNew))) {
            writer.Write(new byte[] {3, 126, 1, 1});
            writer.Write(3);
            writer.Write((short)97);
            writer.Write((short)16);
            writer.Write(new byte[20]);
            foreach (var name in new [] {"Team","Amount"}) {
                byte[] descriptor = new byte[32];
                System.Text.Encoding.ASCII.GetBytes(name).CopyTo(descriptor,0);
                descriptor[11] = (byte)(name=="Team" ? 'C' : 'N');
                descriptor[16] = (byte)(name=="Team" ? 10 : 5);
                writer.Write(descriptor);
            }
            writer.Write((byte)13);
            foreach (var row in new [] {" North        6", " South        9", " North       10"})
                writer.Write(System.Text.Encoding.ASCII.GetBytes(" "+row.Substring(1,5).PadRight(10)+row.Substring(6).Trim().PadLeft(5)));
            writer.Write((byte)26);
        }
        dynamic catalog = Activator.CreateInstance(Type.GetTypeFromProgID("ADOX.Catalog"));
        catalog.Create("Provider=Microsoft.ACE.OLEDB.12.0;Data Source="+db);
        catalog.ActiveConnection.Close();
        string access = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ="+db;
        using (var c = new OdbcConnection(access)) {
            c.Open();
            foreach (string cmd in new [] {"CREATE TABLE Sales (Team TEXT(32), Amount INTEGER)",
                "INSERT INTO Sales VALUES ('North',6)", "INSERT INTO Sales VALUES ('South',9)",
                "INSERT INTO Sales VALUES ('North',10)"})
                new OdbcCommand(cmd,c).ExecuteNonQuery();
        }
        foreach (var item in new [] {
            new [] {access,"Sales"},
            new [] {"Driver={Microsoft Access dBASE Driver (*.dbf, *.ndx, *.mdx)};DBQ="+root,"[sales.dbf]"},
            new [] {"Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};DBQ="+Path.Combine(root,"sales252.xlsx"),"[Data$]"},
            new [] {"Driver={Microsoft Access Text Driver (*.txt, *.csv)};DBQ="+root,"[sales.csv]"}
        }) {
            using (var c = new OdbcConnection(item[0]+";ReadOnly=1;")) {
                c.Open();
                using (var r = new OdbcCommand("SELECT Team, SUM(Amount) AS Total FROM "+item[1]+" GROUP BY Team ORDER BY Team", c).ExecuteReader()) {
                    while (r.Read()) Console.WriteLine(item[1]+" "+r[0]+" "+r[1]);
                }
            }
        }
    }
}
