using System;
using System.Diagnostics;
using System.IO;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Reflection;
using System.Windows.Forms;
using System.Threading;
[assembly: AssemblyTitle("MyD Office Check")]
[assembly: AssemblyCompany("MyD Converter")]
[assembly: AssemblyVersion("1.2.1.0")]

internal static class Check {
 static object Member(object o,string n,BindingFlags f,params object[] a){return o.GetType().InvokeMember(n,f|BindingFlags.OptionalParamBinding,null,o,a,CultureInfo.GetCultureInfo("en-US"));}
 static void Release(object o){if(o!=null&&Marshal.IsComObject(o))Marshal.FinalReleaseComObject(o);}
 static int Probe(bool word){
  string name=word?"Word":"Excel",step="looking up the desktop application";object app=null,collection=null,doc=null,content=null;string temp=Path.Combine(Path.GetTempPath(),"MyDCheck-"+Guid.NewGuid().ToString("N")+".pdf");
  try {
   Type t=Type.GetTypeFromProgID(name+".Application");if(t==null){Console.WriteLine(name+": NOT REGISTERED. MyD cannot find desktop Microsoft "+name+".");return 2;}
   step="starting the desktop application";app=Activator.CreateInstance(t);
   step="applying MyD's Office settings";Member(app,"AutomationSecurity",BindingFlags.SetProperty,3);
   Member(app,"DisplayAlerts",BindingFlags.SetProperty,word?(object)0:false);
   if(!word)Member(app,"EnableEvents",BindingFlags.SetProperty,false);
   Member(app,"Visible",BindingFlags.SetProperty,false);
   string version=Convert.ToString(Member(app,"Version",BindingFlags.GetProperty));
   step="creating a temporary sample";collection=Member(app,word?"Documents":"Workbooks",BindingFlags.GetProperty);
   doc=Member(collection,"Add",BindingFlags.InvokeMethod);
   if(word){content=Member(doc,"Content",BindingFlags.GetProperty);Member(content,"Text",BindingFlags.SetProperty,"MyD Office Check");}
   else {object sh=Member(doc,"ActiveSheet",BindingFlags.GetProperty);try{content=Member(sh,"Range",BindingFlags.GetProperty,"A1");Member(content,"Value2",BindingFlags.SetProperty,"MyD Office Check");}finally{Release(sh);}}
   step="exporting a sample PDF";if(word)Member(doc,"ExportAsFixedFormat",BindingFlags.InvokeMethod,temp,17);else Member(doc,"ExportAsFixedFormat",BindingFlags.InvokeMethod,0,temp);
   if(!File.Exists(temp)||new FileInfo(temp).Length<5)throw new IOException();
   Console.WriteLine(name+" "+version+": PASS. Started successfully and exported a sample PDF.");return 0;
  }catch(Exception e){var x=e.GetBaseException();Console.WriteLine(name+": FAILED while "+step+". "+x.GetType().Name+" (0x"+Marshal.GetHRForException(x).ToString("X8")+").");return 1;}
  finally{Release(content);if(doc!=null){try{Member(doc,"Close",BindingFlags.InvokeMethod,word?(object)0:false);}catch{} Release(doc);}Release(collection);if(app!=null){try{if(word)Member(app,"Quit",BindingFlags.InvokeMethod,0);else Member(app,"Quit",BindingFlags.InvokeMethod);}catch{} Release(app);}try{File.Delete(temp);}catch{}}
 }
 static string Run(string name){
  using(var p=Process.Start(new ProcessStartInfo(Application.ExecutablePath,"--"+name){UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true})){
   if(!p.WaitForExit(600000)){try{p.Kill();}catch{}return name+": timed out after 10 minutes. Check for an Office setup or sign-in window.";}
   string result=p.StandardOutput.ReadToEnd().Trim(); return result.Length>0 ? result : name+": No result. Exit code "+p.ExitCode;
  }
 }
 [STAThread]static int Main(string[] args){
  if(args.Length==1 && (args[0]=="--Word"||args[0]=="--Excel"))return Probe(args[0]=="--Word");
  Application.EnableVisualStyles();
  using(var f=new Form{Text="MyD Office Check",StartPosition=FormStartPosition.CenterScreen,ClientSize=new System.Drawing.Size(595,195),Font=new System.Drawing.Font("Segoe UI",10)}){
   var report=new TextBox{ReadOnly=true,Multiline=true,Dock=DockStyle.Fill,ScrollBars=ScrollBars.Vertical,Text="Testing desktop Word and Excel using temporary samples. Slow Office startup can take several minutes…"};
   var copy=new Button{Text="Copy results",Dock=DockStyle.Bottom,Height=36,Enabled=false};copy.Click+=delegate{Clipboard.SetText(report.Text);};
   f.Controls.Add(report);f.Controls.Add(copy);
   f.Shown+=delegate{var thread=new Thread(delegate(){string text;try{text=Run("Word")+"\r\n\r\n"+Run("Excel");}catch(Exception ex){text="Checker could not finish: "+ex.GetType().Name;}if(!f.IsDisposed&&f.IsHandleCreated)try{f.BeginInvoke((MethodInvoker)delegate{report.Text=text;copy.Enabled=true;});}catch(InvalidOperationException){}});thread.IsBackground=true;thread.Start();};Application.Run(f);
  }return 0;
 }
}

