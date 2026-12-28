using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace MyD {
internal sealed class Office : IDisposable {
    object word, excel;
    static readonly object M=Type.Missing;
    static readonly CultureInfo Locale=CultureInfo.GetCultureInfo("en-US");
    static object Invoke(object obj,string name,BindingFlags flags,params object[] args) {
        try { return obj.GetType().InvokeMember(name,flags|BindingFlags.OptionalParamBinding,null,obj,args,Locale); }
        catch(TargetInvocationException e) { throw e.InnerException ?? e; }
    }
    static object Call(object obj,string name,params object[] a) { return Invoke(obj,name,BindingFlags.InvokeMethod,a); }
    static object Get(object obj,string name,params object[] a) { return Invoke(obj,name,BindingFlags.GetProperty,a); }
    static void Set(object obj,string name,object v) { Invoke(obj,name,BindingFlags.SetProperty,v); }
    static void Release(object obj) { if(obj!=null && Marshal.IsComObject(obj)) Marshal.FinalReleaseComObject(obj); }
    static void Close(object obj,object save) {
        if(obj==null) return;
        try { Call(obj,"Close",save); } catch { } finally { Release(obj); }
    }
    static void Quit(object app,bool isWord) {
        if(app==null) return;
        try { if(isWord) Call(app,"Quit",0); else Call(app,"Quit"); } catch { } finally { Release(app); }
    }
    object Application(bool isWord) {
        object app=isWord?word:excel;
        if(app!=null) return app;
        string name=isWord?"Word":"Excel";
        Type t=Type.GetTypeFromProgID(name+".Application");
        if(t==null) throw new InvalidOperationException("Install desktop Microsoft "+name+" with PDF export on this PC.");
        app=Activator.CreateInstance(t);
        try {
            Set(app,"AutomationSecurity",3);
            if(isWord) Set(app,"DisplayAlerts",0);
            else { Set(app,"DisplayAlerts",false); Set(app,"EnableEvents",false); }
            Set(app,"Visible",false);
        } catch { Quit(app,isWord); throw; }
        if(isWord) word=app; else excel=app;
        return app;
    }
    static string CopyExtension(string path) {
        string orig=Files.Ext(path);
        using(FileStream f=File.OpenRead(path)) {
            byte[] b=new byte[512]; int n=f.Read(b,0,b.Length);
            if(n>=4 && b[0]=='P' && b[1]=='K') {
                try {
                    f.Position=0;
                    using(Package pkg=Package.Open(f,FileMode.Open,FileAccess.Read)) {
                        Uri uri=new Uri("/word/document.xml",UriKind.Relative);
                        if(pkg.PartExists(uri)) {
                            string ct=pkg.GetPart(uri).ContentType.ToLowerInvariant();
                            bool macro=ct.Contains("macroenabled"),template=ct.Contains("template");
                            return template?(macro?".dotm":".dotx"):(macro?".docm":".docx");
                        }
                        if(pkg.PartExists(new Uri("/content.xml",UriKind.Relative))) return ".odt";
                    }
                } catch { }
            } else if(n>4 && b[0]==0xD0 && b[1]==0xCF) return ".doc";
            string start=Encoding.ASCII.GetString(b,0,n).TrimStart();
            if(start.StartsWith(@"{\rtf",StringComparison.OrdinalIgnoreCase)) return ".rtf";
            if(start.StartsWith("<html",StringComparison.OrdinalIgnoreCase) || start.StartsWith("<!DOCTYPE html",StringComparison.OrdinalIgnoreCase)) return ".html";
        }
        return orig.Length>0 && orig.Length<=12?orig:".doc";
    }
    static object OpenWord(object docs,string path,bool repair) {
        string password=Guid.NewGuid().ToString("N");
        return Call(docs,"Open",path,false,true,false,password,password,false,password,password,M,M,false,repair,M,true);
    }
    static void ExportWord(object doc,string output) { Call(doc,"ExportAsFixedFormat",output,17,false,0,0,1,1,0,true,true,1,true,true,false); }
    readonly System.Collections.Generic.List<string> sheetNames=new System.Collections.Generic.List<string>();
    void Tell(string type,string text) { if(type=="ITEM"){sheetNames.Add(text);return;} Console.WriteLine(type+"\t"+Files.Pack(text)); Console.Out.Flush(); }
    void WordFile(string input,string stage,int recovery,bool force) {
        object docs=Get(Application(true),"Documents"),doc=null;
        string output=Path.Combine(stage,"1.pdf");
        try {
            if(!force) {
                try {
                    doc=OpenWord(docs,input,false);
                    ExportWord(doc,output);
                    Tell("ITEM",""); return;
                } catch(Exception) {
                    if(recovery==0) throw;
                    Tell("NOTE","Normal export failed. Trying Word recovery on a temporary copy.");
                    Close(doc,0); doc=null;
                    if(File.Exists(output)) File.Delete(output);
                }
            }
            try {
                string safe=Path.Combine(stage,"repair"+CopyExtension(input));
                Files.Copy(input,safe);
                doc=OpenWord(docs,safe,true);
                if(recovery==2) {
                    string rebuilt=Path.Combine(stage,"rebuilt.docx");
                    // SaveAs is also available in Word 2007.
                    Call(doc,"SaveAs",rebuilt,12);
                    Close(doc,0); doc=null;
                    doc=OpenWord(docs,rebuilt,false);
                }
                ExportWord(doc,output);
            } catch(Exception error) {
                throw new InvalidOperationException("Word could not recover this copy. "+error.Message,error);
            }
            Tell("NOTE",recovery==2?"Recovered using a temporary DOCX.":"Recovered using Word's repair option.");
            Tell("ITEM","");
        } finally { Close(doc,0); Release(docs); }
    }
    void ExcelFile(string input,string stage,bool sheets) {
        object books=Get(Application(false),"Workbooks"),book=null,all=null;
        try {
            string pwd=Guid.NewGuid().ToString("N").Substring(0,12);
            book=Call(books,"Open",input,0,true,M,pwd,pwd,true,M,M,true,false,M,false,true,0);
            if(!sheets) { Call(book,"ExportAsFixedFormat",0,Path.Combine(stage,"1.pdf"),0,true,false); Tell("ITEM",""); return; }
            all=Get(book,"Sheets");
            int total=Convert.ToInt32(Get(all,"Count")), count=0, missed=0;
            for(int i=1;i<=total;i++) {
                object sheet=Get(all,"Item",i);
                try {
                    if(Convert.ToInt32(Get(sheet,"Visible"))!=-1) continue;
                    string title=Convert.ToString(Get(sheet,"Name"));
                    Tell("STEP","Exporting "+title);
                    try {
                        Call(sheet,"Select",true);
                        Call(sheet,"ExportAsFixedFormat",0,Path.Combine(stage,(count+1)+".pdf"),0,true,false);
                        count++; Tell("ITEM",title);
                    } catch(Exception ex) { missed++; Diagnostics.Record("Excel",ex); Tell("WARN",title+" — "+ex.Message); }
                } finally { Release(sheet); }
            }
            if(count==0) throw new InvalidOperationException("Excel found no visible printable sheets. Check the workbook's data and print areas.");
            if(missed>0) Tell("NOTE",missed+" sheet(s) could not be printed.");
        } finally { Release(all); Close(book,false); Release(books); }
    }
    public void Render(string path,string stage,bool isWord,bool sheets,int recovery,bool force) {
        string input=path;
        if(path.Length>200 || Files.Name(path).Length>140) {
            string ext=Files.Ext(path);
            input=Path.Combine(stage,"input"+(ext.Length<=12?ext:""));
            Files.Copy(path,input);
            Tell("NOTE","Opened a short-named temporary copy.");
        }
        if(isWord) WordFile(input,stage,recovery,force); else ExcelFile(input,stage,sheets);
    }
    public static void Worker() {
        using(Office office=new Office()) {
            string line;
            while((line=Console.ReadLine())!=null && line!="QUIT") {
                try {
                    string[] a=line.Split('\t');
                    string input=Files.Unpack(a[0]), destination=Files.Unpack(a[1]);
                    using(var meter=new Licence()){
                        string stage=Path.Combine(Path.GetTempPath(),"MyD-"+Guid.NewGuid().ToString("N"));
                        try {Directory.CreateDirectory(stage);office.sheetNames.Clear();
                            office.Render(input,stage,a[2]=="Word",a[3]=="1",int.Parse(a[4]),a[5]=="1");
                            for(int i=0;i<office.sheetNames.Count;i++)
                                office.Tell("SAVED",Files.Publish(Path.Combine(stage,(i+1)+".pdf"),destination,input,office.sheetNames[i],meter));
                        }finally{Files.CleanTemp(stage);}
                    }
                    Console.WriteLine("OK");
                } catch(Exception e) { Diagnostics.Record("Conversion",e);office.Tell("ERROR",e.Message); }
                Console.Out.Flush();
            }
        }
    }
    public void Dispose() { Quit(word,true); Quit(excel,false); word=excel=null; }
}
}
