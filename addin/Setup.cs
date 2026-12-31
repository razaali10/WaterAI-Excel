using System;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Windows.Forms;
using Microsoft.Win32;
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyProduct("WaterAI Excel")]
class Setup {
 static string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Programs","WaterAI-1.0");
 static string menu=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs),"WaterAI 1.0");
 const string guid="de514039-cb43-40be-89c0-8e7cf0dff210", key=@"Software\Microsoft\Office\16.0\WEF\Developer";
 static string[] labels={"New WaterAI workbook","Open saved WaterAI workbook","Stop WaterAI host"};
 static string[] modes={"open","saved","stop"};
 static string exe=Path.Combine(dir,"WaterAI.exe");
 static string hash(Stream s){using(s)using(var h=SHA256.Create())return BitConverter.ToString(h.ComputeHash(s));}
 static void Check(bool cond,string message){if(!cond)throw new Exception(message);}
 static void Startup(bool remove,bool apply){
 string file=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Startup),"WaterAI 1.0 Host.lnk");
 dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
 dynamic link=shell.CreateShortcut(file);
 if(File.Exists(file)){
 bool own=String.Equals((string)link.TargetPath,exe,StringComparison.OrdinalIgnoreCase) && (string)link.Arguments=="serve";
 if(remove){if(own && apply)File.Delete(file);return;}
 Check(own,"Startup shortcut belongs to another application: "+file);
 }
 if(remove||!apply)return;
 link.TargetPath=exe;link.Arguments="serve";link.WorkingDirectory=dir;
 link.Description="Serve the WaterAI Excel pane on localhost at sign-in";link.Save();
 dynamic saved=shell.CreateShortcut(file);
 Check(File.Exists(file) && (string)saved.TargetPath==exe && (string)saved.Arguments=="serve" && (string)saved.WorkingDirectory==dir,"Could not verify Startup shortcut.");
 }
 [STAThread]static int Main(string[] args){
 bool quiet=Array.IndexOf(args,"/quiet")>=0,remove=Array.IndexOf(args,"/remove")>=0;
 try{
 if(!quiet&&MessageBox.Show(remove?"Unregister WaterAI 1.0 and remove its installed files? Your workbooks will remain.":"Install WaterAI 1.0 for this account? This registers a developer task pane for Excel at localhost:41990 and starts the local host automatically at each Windows sign-in. Close WaterAI 1.0 workbooks first.","WaterAI setup",MessageBoxButtons.OKCancel)!=DialogResult.OK)return 2;
 if(!remove)Check(Type.GetTypeFromProgID("Excel.Application")!=null,"Install desktop Excel first.");
 if(Directory.Exists(dir))Check((File.GetAttributes(dir)&FileAttributes.ReparsePoint)==0,"Unexpected installation path.");
 using(var archive=new ZipArchive(Assembly.GetExecutingAssembly().GetManifestResourceStream("payload"),ZipArchiveMode.Read)){
 foreach(var entry in archive.Entries){
 string dest=Path.GetFullPath(Path.Combine(dir,entry.FullName));
 Check(dest.StartsWith(dir+"\\",StringComparison.OrdinalIgnoreCase),"Invalid payload path.");
 if(File.Exists(dest))Check(hash(File.OpenRead(dest))==hash(entry.Open()),"Different file already exists. Move it before continuing: "+dest);
 }
 using(var reg=Registry.CurrentUser.CreateSubKey(key)){
 string old=reg.GetValue(guid) as string;
 Check(old==null||old==Path.Combine(dir,"manifest.xml"),"Another copy is registered. Unregister it first.");
 Startup(remove,false);
 if(remove){
 Startup(true,true);
 if(File.Exists(exe)){var p=Process.Start(exe,"stop");p.WaitForExit(5000);System.Threading.Thread.Sleep(800);}
 if(old!=null)reg.DeleteValue(guid,false);
 foreach(string name in labels)File.Delete(Path.Combine(menu,name+".lnk"));
 foreach(var entry in archive.Entries)File.Delete(Path.Combine(dir,entry.FullName));
 foreach(string folder in new[]{menu,Path.Combine(dir,"engine"),Path.Combine(dir,"slim"),dir})
 if(Directory.Exists(folder)&&Directory.GetFileSystemEntries(folder).Length==0)Directory.Delete(folder);
 }else{
 foreach(var entry in archive.Entries){
 string dest=Path.Combine(dir,entry.FullName);
 Directory.CreateDirectory(Path.GetDirectoryName(dest));
 if(!File.Exists(dest))entry.ExtractToFile(dest);
 Check(hash(File.OpenRead(dest))==hash(entry.Open()),"File integrity check failed.");
 }
 Directory.CreateDirectory(menu);
 dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
 for(int i=0;i<labels.Length;i++){dynamic link=shell.CreateShortcut(Path.Combine(menu,labels[i]+".lnk"));link.TargetPath=exe;link.Arguments=modes[i];link.WorkingDirectory=dir;link.Save();}
 Startup(false,true);
 reg.SetValue(guid,Path.Combine(dir,"manifest.xml"));
 }
 }}
 if(!quiet)MessageBox.Show(remove?"WaterAI 1.0 removed.":"Installed. Open WaterAI from Start for this session. The host starts automatically at future sign-ins.","WaterAI");
 return 0;
 }catch(Exception ex){if(!quiet)MessageBox.Show(ex.Message,"WaterAI setup");File.WriteAllText(Path.Combine(Path.GetTempPath(),"WaterAI-setup-error.txt"),ex.Message);return 1;}
 }
}
