using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace MyD {
internal sealed class ArchiveOptions {
    public bool Automatic, Rar, Lzma, DateSuffix;
    public bool KeepFolders=true, Verify=true;
    public int Grouping, Level=2, Dictionary;
    public string BatchName="", RarPath="";
    public ArchiveOptions Copy() { return (ArchiveOptions)MemberwiseClone(); }
    public string Extension { get { return Rar?".rar":".zip"; } }
    public static readonly int[] Sizes={0,1,4,16,32};
    public string Engine() {
        if(!Rar) {
            string zip=Path.Combine(Application.StartupPath,@"ZIP tools\7za.exe");
            if(!File.Exists(zip)) throw new FileNotFoundException("The ZIP tools folder is missing. Extract the complete portable ZIP or run Setup again.");
            return zip;
        }
        if(RarPath!="" && ValidRar(RarPath)) return RarPath;
        string found=FindRar();
        if(found=="") throw new FileNotFoundException("RAR creation needs WinRAR 5 or later. Use Locate Rar.exe in Archive options, or choose ZIP.");
        return found;
    }
    public static bool ValidRar(string path) {
        try { return Path.GetFileName(path).Equals("Rar.exe",StringComparison.OrdinalIgnoreCase) && File.Exists(path) && FileVersionInfo.GetVersionInfo(path).FileMajorPart>=5; }
        catch { return false; }
    }
    public static string FindRar() {
        List<string> locations=new List<string>();
        foreach(string hive in new string[]{"HKEY_CURRENT_USER","HKEY_LOCAL_MACHINE"}) try {
            string path=Registry.GetValue(hive+@"\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WinRAR.exe","","") as string;
            if(!string.IsNullOrEmpty(path)) locations.Add(Path.Combine(Path.GetDirectoryName(path.Trim('"')),"Rar.exe"));
        } catch { }
        foreach(string key in new string[]{"ProgramW6432","ProgramFiles","ProgramFiles(x86)"}) {
            string dir=Environment.GetEnvironmentVariable(key);
            if(!string.IsNullOrEmpty(dir)) locations.Add(Path.Combine(dir,@"WinRAR\Rar.exe"));
        }
        return locations.Find(ValidRar)??"";
    }
}
internal sealed class ArchiveGroup {
    public string Name,Folder;
    public List<Entry> Entries=new List<Entry>();
}
internal sealed class ArchiveLog {
    public List<string> Lines=new List<string>(), Paths=new List<string>();
    public int Failed;
    public bool Cancelled;
    public string Summary {
        get { return (Cancelled?"Archiving stopped · ":"")+Paths.Count+" archive"+(Paths.Count==1?"":"s")+" saved"+(Failed>0?" · "+Failed+" archive error"+(Failed==1?"":"s"):""); }
    }
}
// Only paths created under this run's private staging directory are tracked for cleanup.
internal sealed class ArchiveStage : IDisposable {
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool CreateDirectoryW(string path,IntPtr security);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern bool RemoveDirectoryW(string path);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern bool DeleteFileW(string path);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern bool SetFileAttributesW(string path,uint attributes);
    public readonly string Root,Payload;
    readonly List<string> dirs=new List<string>(),files=new List<string>();
    readonly HashSet<string> known=new HashSet<string>(StringComparer.OrdinalIgnoreCase), names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    public ArchiveStage() {
        Root=Path.Combine(Path.GetTempPath(),"MyD-archive-"+Guid.NewGuid().ToString("N"));
        Payload=Path.Combine(Root,"PDFs");
        Directory.CreateDirectory(Payload);
    }
    public void Add(string pdf,string relativeFolder) {
        string parent=Payload;
        foreach(string part in relativeFolder.Split(new char[]{'\\'},StringSplitOptions.RemoveEmptyEntries)) {
            if(part=="."||part=="..") throw new IOException("Invalid archive folder.");
            parent=Files.Join(parent,part);
            if(known.Add(parent)) {
                if(!CreateDirectoryW(Files.Wide(parent),IntPtr.Zero)) throw new Win32Exception(Marshal.GetLastWin32Error());
                dirs.Add(parent);
            }
        }
        string leaf=Files.Name(pdf), path=Files.Join(parent,leaf);
        for(int i=2;!names.Add(path);i++) path=Files.Join(parent,Files.Stem(leaf)+" ("+i+").pdf");
        files.Add(path); Files.Copy(pdf,path);
    }
    public void Dispose() {
        foreach(string p in files) { SetFileAttributesW(Files.Wide(p),128); DeleteFileW(Files.Wide(p)); }
        for(int i=dirs.Count-1;i>=0;i--) RemoveDirectoryW(Files.Wide(dirs[i]));
        Files.CleanTemp(Root);
    }
}
internal static class Archives {
    static string InputFolder(Entry e) { return e.AddedFolder==""?Files.Folder(e.Path):e.AddedFolder; }
    static string SourceName(Entry e) {
        if(e.AddedFolder=="")return Files.Stem(e.Path);
        string n=Files.Name(e.AddedFolder.TrimEnd('\\'));
        if(n.EndsWith(":")) return "Drive "+n.Substring(0,1);
        return n.Length==0?"Converted PDFs":n;
    }
    static List<ArchiveGroup> Groups(List<Entry> entries,ArchiveOptions a,string destination) {
        List<ArchiveGroup> groups=new List<ArchiveGroup>();Dictionary<string,ArchiveGroup> keys=new Dictionary<string,ArchiveGroup>(StringComparer.OrdinalIgnoreCase);
        foreach(Entry e in entries) {
            if(e.Outputs.Count==0) continue;
            bool folder=a.Grouping==0 && e.AddedFolder!="";
            string key=a.Grouping==2?"Batch":folder?"D|"+e.AddedFolder.TrimEnd('\\'):"F|"+e.Path;
            ArchiveGroup g;
            if(!keys.TryGetValue(key,out g)) {
                string where=destination!=""?destination:folder||a.Grouping==2?InputFolder(e):Files.Folder(e.Path);
                g=new ArchiveGroup { Name=folder||a.Grouping==2?SourceName(e):Files.Stem(e.Path), Folder=where };
                keys.Add(key,g); groups.Add(g);
            }
            g.Entries.Add(e);
        }
        if(a.Grouping==2 && groups.Count>0) {
            ArchiveGroup g=groups[0];
            bool same=g.Entries.TrueForAll(delegate(Entry e){return string.Equals(InputFolder(e).TrimEnd('\\'),InputFolder(g.Entries[0]).TrimEnd('\\'),StringComparison.OrdinalIgnoreCase);});
            if(a.BatchName.Trim().Length>0) g.Name=a.BatchName.Trim();
            else if(g.Entries.Count>1) g.Name=same?Files.Name(InputFolder(g.Entries[0]).TrimEnd('\\')):"Converted PDFs";
        }
        return groups;
    }
    static string Relative(Entry e,bool showRoot) {
        if(e.AddedFolder=="") return showRoot?Files.Clean(Files.Name(Files.Folder(e.Path).TrimEnd('\\'))):"";
        string root=e.AddedFolder.TrimEnd('\\'),parent=Files.Folder(e.Path).TrimEnd('\\');
        string relative=parent.StartsWith(root+"\\",StringComparison.OrdinalIgnoreCase)?parent.Substring(root.Length+1):"";
        if(!showRoot) return relative;
        return relative==""?Files.Clean(SourceName(e)):Files.Join(Files.Clean(SourceName(e)),relative);
    }
    static void CheckStop(Func<bool> stop) { if(stop()) throw new OperationCanceledException(); }
    static void RunTool(string program,string args,string cwd,Func<bool> stop) {
        CheckStop(stop);
        using(Process p=new Process()) {
            p.StartInfo=new ProcessStartInfo(program,args){ WorkingDirectory=cwd,UseShellExecute=false,CreateNoWindow=true,RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true };
            StringBuilder tail=new StringBuilder();
            DataReceivedEventHandler collect=delegate(object sender,DataReceivedEventArgs e){
                if(!string.IsNullOrEmpty(e.Data)) lock(tail){ tail.AppendLine(e.Data); if(tail.Length>4000) tail.Remove(0,tail.Length-2800); }
            };
            p.OutputDataReceived+=collect;p.ErrorDataReceived+=collect;
            p.Start();p.StandardInput.Close();p.BeginOutputReadLine();p.BeginErrorReadLine();
            while(!p.WaitForExit(150)) {
                if(stop()) { try {p.Kill();} catch(InvalidOperationException){} p.WaitForExit();throw new OperationCanceledException(); }
            }
            p.WaitForExit();
            if(p.ExitCode!=0) throw new IOException(Path.GetFileName(program)+" returned "+p.ExitCode+". "+tail.ToString().Trim());
        }
    }
    static string Compression(ArchiveOptions a) {
        if(a.Rar) {
            string level=new string[]{"0","1","3","5"}[a.Level];
            return "-cfg- -idq -y -m"+level+(a.Level>0&&a.Dictionary>0?" -md"+ArchiveOptions.Sizes[a.Dictionary]+"m":"");
        }
        string method=a.Level==0?"Copy":a.Lzma?"LZMA":"Deflate";
        return "-tzip -y -bb0 -bsp0 -mmt=2 -mx="+new string[]{"0","1","5","9"}[a.Level]+" -mm="+method+
            (a.Lzma && a.Level>0 && a.Dictionary>0?" -md="+ArchiveOptions.Sizes[a.Dictionary]+"m":"");
    }
    public static ArchiveLog Create(List<Entry> entries,ArchiveOptions a,string destination,Func<bool> stop,Action<string> progress) {
        ArchiveLog log=new ArchiveLog();
        List<ArchiveGroup> groups=Groups(entries,a,destination);
        if(groups.Count==0){log.Lines.Add("There are no converted PDFs in this selection.");return log;}
        string engine;
        try { engine=a.Engine(); } catch(Exception ex){log.Failed=groups.Count;log.Lines.Add(ex.Message);return log;}
        string date=a.DateSuffix?" - "+DateTime.Today.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture):"";
        for(int i=0;i<groups.Count;i++){
            ArchiveGroup g=groups[i];
            string stem=Files.Clean(g.Name)+date;
            try {
                CheckStop(stop);
                progress("Archive "+(i+1)+" of "+groups.Count+" · "+stem+a.Extension);
                using(ArchiveStage stage=new ArchiveStage()) {
                    int count=0;
                    string firstRoot=InputFolder(g.Entries[0]).TrimEnd('\\');
                    bool mixed=a.Grouping==2 && g.Entries.Exists(delegate(Entry e){return !string.Equals(InputFolder(e).TrimEnd('\\'),firstRoot,StringComparison.OrdinalIgnoreCase);});
                    foreach(Entry e in g.Entries) {
                        string rel=a.KeepFolders&&a.Grouping!=1?Relative(e,mixed):"";
                        foreach(string pdf in e.Outputs) {CheckStop(stop);stage.Add(pdf,rel);count++;}
                    }
                    string temp=Path.Combine(stage.Root,"result"+a.Extension), quoted="\""+temp+"\"";
                    RunTool(engine,"a "+Compression(a)+" -r "+quoted+" *",stage.Payload,stop);
                    if(a.Verify) { progress("Testing "+stem+a.Extension+"…");RunTool(engine,"t "+(a.Rar?"-cfg- -idq":"-bb0 -bsp0")+" "+quoted,stage.Payload,stop); }
                    CheckStop(stop);
                    long bytes=new FileInfo(temp).Length;
                    string saved=Files.PublishNamed(temp,g.Folder,stem,a.Extension);
                    log.Paths.Add(saved);
                    log.Lines.Add(saved+Environment.NewLine+"    "+count+" PDF"+(count==1?"":"s")+" · "+bytes.ToString("N0")+" bytes"+(a.Verify?" · integrity test passed":""));
                }
            } catch(OperationCanceledException){log.Cancelled=true;log.Lines.Add("Archiving stopped. Completed archives are listed above.");break;}
            catch(Exception ex){Diagnostics.Record("Archive",ex);log.Failed++;log.Lines.Add("Could not create "+stem+a.Extension+" in "+g.Folder+Environment.NewLine+ex.Message);}
        }
        return log;
    }
}
}
