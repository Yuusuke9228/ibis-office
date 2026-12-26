// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
using System;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

class WebExcelProbe {
    static void Serve(TcpListener listener) {
        try {
            while (true) {
                using (var c = listener.AcceptTcpClient()) {
                    c.ReceiveTimeout = 4000;
                    var s = c.GetStream();
                    var buf = new byte[4096];
                    int n = s.Read(buf,0,buf.Length);
                    if (n==0) continue;
                    bool wrapped = Encoding.ASCII.GetString(buf,0,n).StartsWith("GET /files ");
                    var json = "[{\"Team\":\"North\",\"Amount\":6},{\"Team\":\"South\",\"Amount\":9},{\"Team\":\"North\",\"Amount\":10}]";
                    if (wrapped) json = "{\"files\":"+json+"}";
                    var data = Encoding.ASCII.GetBytes("HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nConnection: close\r\nContent-Length: "+json.Length+"\r\n\r\n"+json);
                    s.Write(data,0,data.Length);
                }
            }
        } catch (SocketException) { }
    }
    [STAThread] static void Main() {
        Check(false);
        Check(true);
    }
    static void Check(bool wrapped) {
        int index=1;
        dynamic x = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        if (x.Visible || x.Workbooks.Count != 0) throw new Exception("Expected private Excel");
        dynamic book=null;
        var listener = new TcpListener(IPAddress.Loopback,0);
        try {
            listener.Start();
            new Thread(()=>Serve(listener)){IsBackground=true}.Start();
            var url="http://127.0.0.1:"+((IPEndPoint)listener.LocalEndpoint).Port+(wrapped?"/files":"/sales");
            x.DisplayAlerts=false;
            book=x.Workbooks.Add();
            dynamic sheet=book.Worksheets[1];
            book.Queries.Add("Sales","let Source = Table.FromRecords(Json.Document(Web.Contents(\""+url+"\"))"+(wrapped?"[files]":"")+") in Source");
            dynamic list=sheet.ListObjects.Add(0,"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales;Extended Properties=\"\"",Type.Missing,1,sheet.Range["A1"]);
            dynamic qt=list.QueryTable;
            qt.CommandType=2;
            qt.CommandText="SELECT * FROM [Sales]";
            if (!qt.Refresh(false)) throw new Exception("Refresh canceled");
            foreach(string row in new[]{"Team|Amount","North|6","South|9","North|10"}) {
                string actual=Convert.ToString(sheet.Cells[index,1].Value2)+"|"+Convert.ToString(sheet.Cells[index,2].Value2);
                if(row!=actual) throw new Exception(actual);
                index++;
            }
            Console.WriteLine("PASS Web.Contents "+(wrapped?"files ":"array ")+x.Version+" build "+x.Build);
        } finally {
            listener.Stop();
            if(book!=null) book.Close(false);
            if(x.Workbooks.Count==0) x.Quit();
        }
    }
}
