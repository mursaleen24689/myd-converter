using System;
using System.IO;
using System.Threading;
using System.Text;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Text.RegularExpressions;

namespace MyD {
internal static class Diagnostics {
    static readonly string Dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),@"MyD Converter\Diagnostics");
    static readonly string MutexName=@"Global\MyD-Diagnostics-"+Activation.RequestCode;
    static void Locked(Action work){
        using(var m=new Mutex(false,MutexName)){bool held=false;try{try{held=m.WaitOne(3000,false);}catch(AbandonedMutexException){held=true;}if(held)work();}finally{if(held)m.ReleaseMutex();}}
    }
    static string[] Records(){if(!Directory.Exists(Dir))return new string[0];string[] f=Directory.GetFiles(Dir,"*.event");Array.Sort(f,StringComparer.Ordinal);return f;}
    internal static void Record(string op,Exception error){
        try{Locked(delegate{
            Directory.CreateDirectory(Dir);
            if(!Regex.IsMatch(op,@"^(Word|Excel|Conversion|Archive|Input|Output|Worker|Startup|Activation|UserInterface|Unexpected)$"))op="Other";
            var ex=error==null?null:error.GetBaseException();
            string type=ex==null?"Unknown":ex.GetType().Name;
            if(!Regex.IsMatch(type,@"^[A-Za-z0-9_]{1,80}$"))type="Exception";
            string code=ex==null?"00000000":Marshal.GetHRForException(ex).ToString("X8");
            string record=DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ")+" | "+ProductInfo.Version+" | Windows "+Environment.OSVersion.Version+" | "+op+" | "+type+" | "+code;
            string file=Path.Combine(Dir,DateTime.UtcNow.Ticks+"-"+Guid.NewGuid().ToString("N")+".event");
            File.WriteAllText(file,record);
            string[] rows=Records();for(int i=0;i<rows.Length;i++)if(i<rows.Length-64||File.GetLastWriteTimeUtc(rows[i])<DateTime.UtcNow.AddDays(-30)){
                File.Delete(rows[i]+".pending");File.Delete(rows[i]+".pending.handoff");File.Delete(rows[i]);
            }
        });}catch{}
    }
    public static string Preview(){var b=new StringBuilder();foreach(string f in Records())try{b.AppendLine(File.ReadAllText(f));}catch(IOException){}return b.ToString();}
    public static void Show(Form parent) {
        using(var f=new Form {Text="Local diagnostics",Icon=parent.Icon,Font=parent.Font,
            StartPosition=FormStartPosition.CenterParent,ClientSize=new Size(680,420)}) {
            var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(16),RowCount=3,ColumnCount=1};
            f.Controls.Add(layout);
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,58));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,48));
            layout.Controls.Add(new Label{Text="Errors stay on this PC. Each entry lists the time, app and Windows versions, operation, error type and code. Review the log before sharing it.",Dock=DockStyle.Fill},0,0);
            string log=Preview();
            layout.Controls.Add(new TextBox{Text=log.Length==0?"No local errors recorded.":log,ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Both,WordWrap=false,Dock=DockStyle.Fill},0,1);
            var buttons=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft};
            var close=new Button{Text="Close",DialogResult=DialogResult.OK,Size=new Size(90,32)};
            var save=new Button{Text="Save log",Enabled=log.Length>0,Size=new Size(110,32)};
            save.Click+=delegate{using(var dlg=new SaveFileDialog{FileName="MyD-diagnostic-log.txt",Filter="Text files|*.txt"}){
                if(dlg.ShowDialog(f)==DialogResult.OK)try{File.WriteAllText(dlg.FileName,log,Encoding.UTF8);}
                catch(Exception){MessageBox.Show(f,"Could not save the log. Choose a writable folder.");}
            }};
            buttons.Controls.Add(close);buttons.Controls.Add(save);layout.Controls.Add(buttons,0,2);
            f.CancelButton=close; f.ShowDialog(parent);
        }
    }
}
}
