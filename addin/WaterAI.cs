using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Diagnostics;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
class WaterAI {
 const string id="de514039-cb43-40be-89c0-8e7cf0dff210", key=@"Software\Microsoft\Office\16.0\WEF\Developer";
 static string root=AppDomain.CurrentDomain.BaseDirectory;
 static string home=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WaterAI10");
 static bool qa; static string[] files={"index.html","ui.mjs","map.mjs","persist.mjs","solver.mjs","index.mjs","slim/index.mjs","engine/index.mjs","engine/_engine.mjs","engine/EpanetEngine.wasm","Net1.inp","Net3.inp","L-TOWN.inp"};
 static string Line(StreamReader r){var line=new StringBuilder();for(int i=0;i<8192;i++){int b=r.Read();if(b<0)throw new EndOfStreamException();if(b==10)return line.ToString().TrimEnd((char)13);line.Append((char)b);}throw new InvalidDataException();}
 static void Handle(object o){
 using(var client=(TcpClient)o)try{
 client.ReceiveTimeout=4000;client.SendTimeout=10000;
 var s=client.GetStream();var rd=new StreamReader(s,Encoding.ASCII);
 string first=Line(rd);if(first==null||!first.StartsWith("GET "))return;
 string route=first.Split(' ')[1].Split('?')[0];bool ok=false;
 for(int i=0;i<80;i++){var h=Line(rd);if(String.IsNullOrEmpty(h))break;if(h.ToLowerInvariant()=="host: localhost:41990")ok=true;}
 if(!ok)return;
 if(!route.StartsWith("/"))return;string f=route=="/"?"index.html":route.Substring(1);
 bool found=(qa||f!="L-TOWN.inp")&&Array.IndexOf(files,f)>=0&&File.Exists(f);
 if(qa && f=="qa"){found=true;f="index.html";} var body=found?File.ReadAllBytes(f):new byte[0];
 string mime=f.EndsWith(".mjs")?"text/javascript":f.EndsWith(".wasm")?"application/wasm":f.EndsWith(".html")?"text/html; charset=utf-8":"text/plain";
 var b=Encoding.ASCII.GetBytes("HTTP/1.1 "+(found?"200 OK":"404 Not Found")+"\r\nContent-Type: "+mime+"\r\nContent-Length: "+body.Length+"\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\nConnection: close\r\n\r\n");
 s.Write(b,0,b.Length);s.Write(body,0,body.Length);
 }catch(Exception){}
 }
 [STAThread] static void Main(string[] args){
 try{
 Directory.SetCurrentDirectory(root);
 string mode=args.Length==0?"open":args[0];
 using(var stop=new EventWaitHandle(false,EventResetMode.ManualReset,"Local\\WaterAI10-stop")){
 if(mode=="remove"||mode=="stop"){
 stop.Set();
 if(mode=="remove")using(var k=Registry.CurrentUser.OpenSubKey(key,true)){
 if(k!=null&&String.Equals(k.GetValue(id) as string,Path.Combine(root,"manifest.xml"),StringComparison.OrdinalIgnoreCase))k.DeleteValue(id,false);}
 return;}
 foreach(var f in files)if(f!="L-TOWN.inp"&&!File.Exists(f))throw new Exception("Extract the entire ZIP. Missing "+f);
 Directory.CreateDirectory(home);
 bool primary;
 using(var m=new Mutex(true,"Local\\WaterAI10-host",out primary)){
 TcpListener server=null;
 if(primary){qa=mode=="qa";
 stop.Reset();server=new TcpListener(IPAddress.Loopback,41990);server.ExclusiveAddressUse=true;server.Start();
 File.WriteAllText(Path.Combine(home,"root.txt"),root);
 new Thread(()=>{try{while(true)ThreadPool.QueueUserWorkItem(Handle,server.AcceptTcpClient());}catch(SocketException){}}){IsBackground=true}.Start();
 }else if(File.ReadAllText(Path.Combine(home,"root.txt"))!=root)throw new Exception("Stop the previous WaterAI 1.0 server before switching folders.");
 using(var k=Registry.CurrentUser.CreateSubKey(key))k.SetValue(id,Path.Combine(root,"manifest.xml"));
 if(mode=="saved"){
 using(var dlg=new OpenFileDialog()){dlg.Filter="WaterAI workbook|*.xlsx";dlg.RestoreDirectory=true;
 if(dlg.ShowDialog()==DialogResult.OK)Process.Start(new ProcessStartInfo("excel.exe","\""+dlg.FileName+"\""){UseShellExecute=true});}
 }
 if(mode=="open"){
 string path=Path.Combine(home,"WaterAI-"+DateTime.Now.ToString("yyyyMMdd-HHmmss-fff")+".xlsx");
 File.Copy("WaterAI.xlsx",path);Process.Start(new ProcessStartInfo("excel.exe","\""+path+"\""){UseShellExecute=true});
 }
 if(primary){qa=mode=="qa";stop.WaitOne();server.Stop();}
 }}
 }catch(Exception e){MessageBox.Show(e.Message,"WaterAI 1.0");Environment.ExitCode=1;}
 }
}

