// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
using System;
using System.IO;
using System.Threading;

// Run under x64 with ACE installed. The harness reads the same file while DAO holds it.
class AccessOpenProbe252 {
    [STAThread] static void Main(string[] args) {
        string path = Path.GetFullPath(args[0]);
        if (File.Exists(path)) throw new IOException("Use a fresh fixture path");
        dynamic engine = Activator.CreateInstance(Type.GetTypeFromProgID("DAO.DBEngine.120"));
        dynamic db = engine.CreateDatabase(path, ";LANGID=0x0409;CP=1252;COUNTRY=0", 128);
        try {
            db.Execute("CREATE TABLE Digits (D LONG)", 128);
            for (int i=0; i<10; ++i) db.Execute("INSERT INTO Digits VALUES ("+i+")", 128);
            db.Execute("SELECT CLng(A.D+B.D*10+C.D*100+E.D*1000+F.D*10000+G.D*100000) AS Id INTO Big FROM Digits AS A, Digits AS B, Digits AS C, Digits AS E, Digits AS F, Digits AS G", 128);
            dynamic rs = db.OpenRecordset("SELECT Count(*) AS N, Sum(CDbl(Id)) AS Total FROM Big");
            if ((int)rs.Fields[0].Value != 1000000 || (double)rs.Fields[1].Value != 499999500000d)
                throw new Exception("Wrong source totals");
            rs.Close();
        } finally { db.Close(); }
        db = engine.OpenDatabase(path, false, true);
        try {
            Console.WriteLine("OPEN 1000000 499999500000");
            for (int i=0; i<300 && !File.Exists(path+".close"); ++i) Thread.Sleep(1000);
        } finally { db.Close(); }
        Console.WriteLine("DONE");
    }
}
