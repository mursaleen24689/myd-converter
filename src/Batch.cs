using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace MyD {
internal sealed class Entry {
    public string Path,Kind,Status="Ready",Detail="";
    public string AddedFolder="";
    public List<string> Outputs=new List<string>();
    public ListViewItem Row;
    public Entry(string path,string kind) { Path=path; Kind=kind; }
}
internal sealed class RenderSession : IDisposable {
    readonly Queue<string> messages=new Queue<string>();
    Process child;
    void Start() {
        child=new Process();
        child.StartInfo=new ProcessStartInfo(Application.ExecutablePath,"--office-worker") {
            UseShellExecute=false, CreateNoWindow=true,RedirectStandardInput=true,RedirectStandardOutput=true
        };
        child.OutputDataReceived+=delegate(object sender,DataReceivedEventArgs a) {
            lock(messages) { messages.Enqueue(a.Data); Monitor.PulseAll(messages); }
        };
        child.Start(); child.BeginOutputReadLine();
    }
    string Next() {
        lock(messages) {
            while(messages.Count==0) {
                if(!Monitor.Wait(messages,TimeSpan.FromMinutes(10))) throw new TimeoutException("Office did not respond for 10 minutes. Check for a password, security or printer prompt, then retry.");
            }
            string line=messages.Dequeue();
            if(line==null) throw new IOException("The Office conversion process closed unexpectedly.");
            return line;
        }
    }
    public void Run(Entry e,string destination,bool sheets,int recovery,bool force,Action<string> progress) {
        
        List<string> notes=new List<string>();
        
        bool warning=false;
        e.Outputs.Clear();
        try {
            
            if(child==null) Start();
            child.StandardInput.WriteLine(string.Join("\t",new string[]{Files.Pack(e.Path),Files.Pack(destination),e.Kind,sheets?"1":"0",recovery.ToString(),force?"1":"0"}));
            child.StandardInput.Flush();
            while(true) {
                string line=Next();
                if(line=="OK") break;
                int tab=line.IndexOf('\t');
                if(tab<0) throw new IOException("The Office worker returned an unreadable response.");
                string op=line.Substring(0,tab),info=Files.Unpack(line.Substring(tab+1));
                if(op=="ERROR") throw new ApplicationException(info);
                if(op=="SAVED") e.Outputs.Add(info);
                else if(op=="STEP") progress(info);
                else { notes.Add(info); if(op=="WARN") warning=true; progress(info); }
            }
            
            if(e.Outputs.Count==0) throw new IOException("Office returned no PDFs.");
            e.Status=warning?"Partial":"Done";
        } catch(Exception ex) {
            if(!(ex is ApplicationException))Diagnostics.Record("Worker",ex);
            e.Status=e.Outputs.Count>0?"Partial":"Failed"; notes.Add(ex.Message);
            // A failed Office session can keep a broken document or disconnected COM server.
            // Start fresh for the next item, while successful items reuse the same session.
            Stop();
        } finally {
            
            e.Detail=string.Join(Environment.NewLine,notes.ToArray());
        }
    }
    void Stop() {
        if(child==null) return;
        try {
            if(!child.HasExited) {
                try { child.StandardInput.WriteLine("QUIT"); child.StandardInput.Close(); } catch { }
                if(!child.WaitForExit(4500)) { child.Kill(); child.WaitForExit(2500); }
            }
            if(child.HasExited) child.WaitForExit();
        } catch { } finally { child.Dispose(); child=null; lock(messages) messages.Clear(); }
    }
    public void Dispose() { Stop(); }
}
}
