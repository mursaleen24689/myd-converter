using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace MyD {
internal static class Files {
    public const string WordTypes = ".doc .docx .docm .dot .dotx .dotm .rtf .odt .ott .txt .wps .wpd .htm .html .mht .mhtml .xml .docxml";
    public const string ExcelTypes = ".xls .xlsx .xlsm .xlsb .xlt .xltx .xltm .ods .ots .csv .tsv .tab .slk .dif .prn .dbf .xlw .xlxml";
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern bool CopyFileW(string src, string dst, bool failIfExists);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern bool MoveFileW(string src, string dst);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] static extern bool DeleteFileW(string file);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] static extern uint GetFileAttributesW(string file);
    [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)]
    struct FindData {
        public uint Attr;
        public System.Runtime.InteropServices.ComTypes.FILETIME Created, Accessed, Modified;
        public uint HighSize, LowSize, Reserved1, Reserved2;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst=260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst=14)] public string Alternate;
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern IntPtr FindFirstFileW(string pattern, out FindData item);
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern bool FindNextFileW(IntPtr h, out FindData item);
    [DllImport("kernel32.dll")] static extern bool FindClose(IntPtr h);
    public static string Wide(string p) {
        if (p.StartsWith(@"\\?\")) return p;
        if (p.StartsWith(@"\\")) return @"\\?\UNC\" + p.Substring(2);
        return @"\\?\" + p;
    }
    public static string Full(string p) {
        p = p.Replace('/', '\\');
        if (p.StartsWith(@"\\") || (p.Length > 2 && p[1] == ':' && p[2] == '\\')) return p;
        return Path.GetFullPath(p);
    }
    public static string Join(string dir, string name) { return dir.TrimEnd('\\') + "\\" + name; }
    public static string Name(string p) { return p.Substring(p.LastIndexOf('\\')+1); }
    public static string Folder(string p) {
        int i = p.LastIndexOf('\\');
        return i == 2 && p[1] == ':' ? p.Substring(0,3) : p.Substring(0,i);
    }
    public static string Ext(string p) { return Path.GetExtension(Name(p)).ToLowerInvariant(); }
    public static string Stem(string p) { return Path.GetFileNameWithoutExtension(Name(p)); }
    public static bool DirectoryExists(string p) { uint a=GetFileAttributesW(Wide(p)); return a!=uint.MaxValue && (a & 16)!=0; }
    public static string Kind(string p) {
        string ext=Ext(p);
        if (ext.Length==0 || Name(p).StartsWith("~$")) return "";
        if (ext==".xml") {
            try {
                using (XmlReader r=XmlReader.Create(p,new XmlReaderSettings {ProhibitDtd=true,XmlResolver=null})) {
                    r.MoveToContent();
                    if (r.NamespaceURI=="urn:schemas-microsoft-com:office:spreadsheet" || r.NamespaceURI.IndexOf("spreadsheetml",StringComparison.OrdinalIgnoreCase)>=0) return "Excel";
                }
            } catch { }
        }
        if ((" "+WordTypes+" ").Contains(" "+ext+" ")) return "Word";
        return (" "+ExcelTypes+" ").Contains(" "+ext+" ") ? "Excel" : "";
    }
    public static string Patterns(string types) { return "*"+types.Replace(" ",";*"); }
    public static IEnumerable<string> Scan(string root, bool deep, List<string> errors) {
        Stack<string> pending=new Stack<string>(); pending.Push(root);
        while(pending.Count>0) {
            string dir=pending.Pop();
            FindData f;
            IntPtr h=FindFirstFileW(Wide(Join(dir,"*")),out f);
            if(h==new IntPtr(-1)) { int err=Marshal.GetLastWin32Error(); if(err!=2) errors.Add(dir+" — "+new Win32Exception(err).Message); continue; }
            try {
                do {
                    if(f.Name=="." || f.Name=="..") continue;
                    string path=Join(dir,f.Name);
                    if((f.Attr & 16)!=0) { if(deep && (f.Attr & 1024)==0) pending.Push(path); }
                    else if(Kind(path)!="") yield return path;
                } while(FindNextFileW(h,out f));
                int error=Marshal.GetLastWin32Error();
                if(error!=18) errors.Add(dir+" — "+new Win32Exception(error).Message);
            } finally { FindClose(h); }
        }
    }
    public static void Copy(string from,string to) {
        if(!CopyFileW(Wide(from),Wide(to),true)) throw new IOException("Could not copy "+Name(from)+". "+new Win32Exception(Marshal.GetLastWin32Error()).Message);
    }
    public static string Hash(string s) {
        using(SHA256 sha=SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(s)),0,4).Replace("-","").ToLowerInvariant();
    }
    public static string Clean(string s) {
        foreach(char c in Path.GetInvalidFileNameChars()) s=s.Replace(c,'_');
        s=s.Trim().TrimEnd('.',' ');
        if(s.Length==0) s="Document";
        if(System.Text.RegularExpressions.Regex.IsMatch(s,@"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)",System.Text.RegularExpressions.RegexOptions.IgnoreCase)) s="_"+s;
        return s;
    }
    public static string Publish(string staged,string dir,string input,string sheet,Licence meter) {
        using(FileStream f=File.OpenRead(staged)) {
            byte[] head=new byte[5];
            if(f.Length<10 || f.Read(head,0,5)!=5 || Encoding.ASCII.GetString(head)!="%PDF-") throw new IOException("Office did not produce a valid PDF.");
        }
        string baseName=Clean(Stem(input)), suffix=sheet.Length==0 ? "" : " - "+Clean(sheet);
        int budget=Math.Min(180,Math.Max(28,243-dir.Length));
        string stem=baseName+suffix;
        if(stem.Length>budget) {
            string tag="~"+Hash(input+"|"+sheet);
            if(suffix.Length>budget/2) suffix=suffix.Substring(0,budget/2);
            int take=Math.Min(baseName.Length,budget-tag.Length-suffix.Length);
            if(take>0 && Char.IsHighSurrogate(baseName[take-1])) take--;
            stem=baseName.Substring(0,take).TrimEnd(' ','.')+tag+suffix;
        }
        return PublishNamed(staged,dir,stem,".pdf",meter);
    }
    public static string PublishNamed(string staged,string dir,string stem,string extension,Licence meter=null) {
        int budget=Math.Min(180,Math.Max(28,243-dir.Length));
        if(stem.Length>budget) {
            int cut=budget-9;
            if(Char.IsHighSurrogate(stem[cut-1])) cut--;
            stem=stem.Substring(0,cut)+"~"+Hash(stem);
        }
        string tmp=Join(dir,".myd-"+Guid.NewGuid().ToString("N")+".partial");
        try {
            Copy(staged,tmp);
            for(int i=1;;i++) {
                string candidate=Join(dir,stem+(i==1?"":" ("+i+")")+extension);
                if(meter!=null)meter.BeforeMove(tmp,candidate);
                if(MoveFileW(Wide(tmp),Wide(candidate))) { if(meter!=null)meter.Saved();return candidate; }
                int error=Marshal.GetLastWin32Error();
                if(error!=80 && error!=183) throw new IOException("Could not save "+stem+extension+". "+new Win32Exception(error).Message);
            }
        } finally { DeleteFileW(Wide(tmp)); }
    }
    public static void CleanTemp(string dir) {
        try { foreach(string path in Directory.GetFiles(dir)) File.SetAttributes(path,FileAttributes.Normal); Directory.Delete(dir,true); } catch { }
    }
    public static string Pack(string s) { return Convert.ToBase64String(Encoding.UTF8.GetBytes(s)); }
    public static string Unpack(string s) { return Encoding.UTF8.GetString(Convert.FromBase64String(s)); }
}
}
