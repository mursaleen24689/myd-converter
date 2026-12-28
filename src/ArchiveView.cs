using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace MyD {
internal sealed partial class MainForm {
    ArchiveOptions archiveOptions=new ArchiveOptions();
    ArchiveLog lastArchives;
    readonly Label archiveState=new Label();
    bool archiving;

    Control ArchiveControls() {
        TableLayoutPanel row=Table(2,1);
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        row.Controls.Add(Btn("Archi&ves…",false,delegate{ArchiveDialog();}),0,0);
        archiveState.Dock=DockStyle.Fill;archiveState.TextAlign=ContentAlignment.MiddleLeft;archiveState.ForeColor=Muted;archiveState.Text="PDFs only";
        row.Controls.Add(archiveState,1,0);return row;
    }
    void RequestStop() {
        stopRequested=true;stop.Enabled=false;SetStatus(archiving?"Stopping archive creation…":"Stopping after the current file…");
    }
    void StartArchives(List<Entry> selected,string destination,string conversionSummary) {
        ArchiveOptions options=archiveOptions.Copy();
        busy=archiving=true;stopRequested=false;stop.Text="Stop archive";stop.Enabled=true;UpdateButtons();
        progress.Style=ProgressBarStyle.Marquee;SetStatus("Preparing archives…");
        Thread worker=new Thread(delegate() {
            ArchiveLog log;
            try {log=Archives.Create(selected,options,destination,delegate{return stopRequested;},delegate(string s){BeginInvoke((MethodInvoker)delegate{SetStatus(s);});});}
            catch(Exception e){log=new ArchiveLog();log.Failed=1;log.Lines.Add(e.Message);}
            BeginInvoke((MethodInvoker)delegate {
                lastArchives=log;busy=archiving=false;stop.Text="Stop after file";progress.Style=ProgressBarStyle.Blocks;UpdateButtons();
                SetStatus((conversionSummary==""?"":conversionSummary+" · ")+log.Summary+(log.Failed>0?". See Archives → Last result.":"."));
            });
        });worker.IsBackground=true;worker.Start();
    }
    void ArchiveDialog() {
        ArchiveOptions a=archiveOptions.Copy();bool now=false;
        using(Form f=new Form()) {
            f.Text="Archive options";f.Icon=Icon;f.Font=Font;f.BackColor=Ground;f.ForeColor=Ink;f.StartPosition=FormStartPosition.CenterParent;
            f.AutoScaleMode=AutoScaleMode.Dpi;f.AutoScaleDimensions=new SizeF(96,96);f.FormBorderStyle=FormBorderStyle.Sizable;f.MinimizeBox=f.MaximizeBox=false;f.MinimumSize=new Size(540,470);f.ClientSize=new Size(604,550);
            TableLayoutPanel shell=Table(1,3);shell.Padding=new Padding(12);shell.RowStyles.Add(new RowStyle(SizeType.Percent,100));shell.RowStyles.Add(new RowStyle(SizeType.Absolute,44));shell.RowStyles.Add(new RowStyle(SizeType.Absolute,44));f.Controls.Add(shell);shell.Controls.Add(CreditBlock(false),0,2);
            TabControl tabs=new TabControl{Dock=DockStyle.Fill};shell.Controls.Add(tabs,0,0);
            TabPage setup=new TabPage("Settings"){BackColor=Paper,AutoScroll=true},results=new TabPage("Last result"){BackColor=Paper};tabs.TabPages.Add(setup);tabs.TabPages.Add(results);
            TableLayoutPanel panel=Table(2,12);panel.Padding=new Padding(12,7,12,5);panel.Dock=DockStyle.Top;panel.Height=413;
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,149));panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            foreach(int h in new int[]{33,30,30,30,30,30,30,30,26,26,26,52})panel.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
            setup.Controls.Add(panel);
            CheckBox auto=new CheckBox{Text="Create archives after conversion",Checked=a.Automatic,Dock=DockStyle.Fill,AutoSize=true};panel.Controls.Add(auto,0,0);panel.SetColumnSpan(auto,2);
            ComboBox format=new ComboBox(),group=new ComboBox(),level=new ComboBox(),method=new ComboBox(),dict=new ComboBox();
            TextBox batch=new TextBox {Text=a.BatchName,Dock=DockStyle.Top,MaxLength=180,AccessibleName="Batch archive name"};
            Combo(format,"Archive format","ZIP","RAR");Combo(group,"Create one archive","As added (file or folder)","Per source file","For the whole batch");
            Combo(level,"Compression level","Store only","Fast","Normal","Maximum");Combo(method,"ZIP method","Deflate (standard ZIP)","LZMA (advanced ZIP)");
            dict.AccessibleName="Dictionary size";dict.DropDownStyle=ComboBoxStyle.DropDownList;dict.Dock=DockStyle.Top;
            string[] labels={"Archive format","Create one archive","Batch name (optional)","Compression level","ZIP method","Dictionary size"};
            Control[] controls={format,group,batch,level,method,dict};
            for(int i=0;i<labels.Length;i++){panel.Controls.Add(LabelOf(labels[i],10,false),0,i+1);panel.Controls.Add(controls[i],1,i+1);}
            format.SelectedIndex=a.Rar?1:0;group.SelectedIndex=a.Grouping;level.SelectedIndex=a.Level;method.SelectedIndex=a.Lzma?1:0;
            Label engine=new Label{Dock=DockStyle.Fill,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft,ForeColor=Muted};
            string rar=a.RarPath!=""&&ArchiveOptions.ValidRar(a.RarPath)?a.RarPath:ArchiveOptions.FindRar();
            Button locate=Btn("Locate Rar.exe…",false,delegate{
                using(OpenFileDialog d=new OpenFileDialog{Title="Locate the WinRAR command-line archiver",Filter="WinRAR console archiver (Rar.exe)|Rar.exe",FileName="Rar.exe",RestoreDirectory=true}) {
                    if(d.ShowDialog(f)!=DialogResult.OK)return;
                    if(!ArchiveOptions.ValidRar(d.FileName)){MessageBox.Show(f,"Choose Rar.exe from a WinRAR 5 or later installation.","WinRAR");return;}
                    rar=d.FileName;engine.Text="WinRAR found";tips.SetToolTip(engine,rar);
                }
            });
            panel.Controls.Add(locate,0,7);panel.Controls.Add(engine,1,7);
            CheckBox keep=new CheckBox{Text="Keep source subfolders inside archives",Checked=a.KeepFolders,Dock=DockStyle.Fill};
            CheckBox dated=new CheckBox{Text="Add today’s date to archive names",Checked=a.DateSuffix,Dock=DockStyle.Fill};
            CheckBox verify=new CheckBox{Text="Test each archive before saving",Checked=a.Verify,Dock=DockStyle.Fill};
            panel.Controls.Add(keep,0,8);panel.SetColumnSpan(keep,2);panel.Controls.Add(dated,0,9);panel.SetColumnSpan(dated,2);panel.Controls.Add(verify,0,10);panel.SetColumnSpan(verify,2);
            Label hint=LabelOf("",9,false);hint.ForeColor=Muted;panel.Controls.Add(hint,0,11);panel.SetColumnSpan(hint,2);
            int remembered=a.Dictionary;bool free=false;
            MethodInvoker sync=delegate{
                bool isRar=format.SelectedIndex==1, store=level.SelectedIndex==0, flexible=!store&&(isRar||method.SelectedIndex==1);
                if(free && dict.SelectedIndex>=0)remembered=dict.SelectedIndex;
                free=flexible;dict.Items.Clear();
                if(flexible){dict.Items.AddRange(new string[]{"Automatic","1 MB","4 MB","16 MB","32 MB"});dict.SelectedIndex=remembered;}
                else{dict.Items.Add(store?"None (stored)":"32 KB (Deflate)");dict.SelectedIndex=0;}
                dict.Enabled=flexible;method.Enabled=!isRar&&!store;batch.Enabled=group.SelectedIndex==2;keep.Enabled=group.SelectedIndex!=1;locate.Visible=isRar;
                engine.Text=isRar?(rar==""?"WinRAR required":"WinRAR found"):"ZIP writer included";tips.SetToolTip(engine,rar);
                hint.Text=!isRar && !store && method.SelectedIndex==1?"LZMA ZIP needs a compatible reader such as 7-Zip or WinRAR. A larger dictionary uses more memory. Separate PDFs are kept.":
                    group.SelectedIndex==2?"The combined archive goes in your chosen PDF folder, or the first included source folder. Separate PDFs are kept.":
                    "Archives use the source name and PDF destination. A folder added to the queue gets its archive inside that folder when using original locations.";
            };
            format.SelectedIndexChanged+=delegate{sync();};level.SelectedIndexChanged+=delegate{sync();};method.SelectedIndexChanged+=delegate{sync();};group.SelectedIndexChanged+=delegate{sync();};sync();
            BuildResultTab(f,results);
            FlowLayoutPanel actions=Flow();actions.FlowDirection=FlowDirection.RightToLeft;shell.Controls.Add(actions,0,1);
            Action<bool> confirm=delegate(bool immediate){
                a.Automatic=auto.Checked;a.Rar=format.SelectedIndex==1;a.RarPath=rar;a.Grouping=group.SelectedIndex;a.BatchName=batch.Text.Trim();
                a.Level=level.SelectedIndex;a.Dictionary=free?dict.SelectedIndex:remembered;a.Lzma=method.SelectedIndex==1;a.KeepFolders=keep.Checked;a.Verify=verify.Checked;a.DateSuffix=dated.Checked;
                if(a.Automatic||immediate) try{a.Engine();}catch(Exception ex){tabs.SelectedIndex=0;MessageBox.Show(f,ex.Message,"Archive writer");return;}
                now=immediate;f.DialogResult=DialogResult.OK;
            };
            Button apply=Btn("Apply",true,delegate{confirm(false);});Button cancel=Btn("Cancel",false,delegate{f.DialogResult=DialogResult.Cancel;});
            Button create=Btn("Archive saved PDFs now",false,delegate{confirm(true);});create.Enabled=entries.Exists(delegate(Entry e){return e.Outputs.Count>0;});
            actions.Controls.Add(apply);actions.Controls.Add(cancel);actions.Controls.Add(create);f.CancelButton=cancel;f.AcceptButton=apply;
            if(f.ShowDialog(this)!=DialogResult.OK)return;
        }
        archiveOptions=a;archiveState.Text=a.Automatic?(a.Rar?"PDFs + RAR":"PDFs + ZIP"):"PDFs only";
        if(now) StartArchives(new List<Entry>(entries),dest.SelectedIndex==0?"":chosen,"");
    }
    void BuildResultTab(Form owner,TabPage tab) {
        TableLayoutPanel layout=Table(1,3);layout.Padding=new Padding(10);layout.RowStyles.Add(new RowStyle(SizeType.Absolute,32));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,40));tab.Controls.Add(layout);
        ArchiveLog log=lastArchives;layout.Controls.Add(LabelOf(log==null?"Archive results":log.Summary,12,true),0,0);
        string report=log==null?"Completed archives and any errors will appear here.":string.Join(Environment.NewLine+Environment.NewLine,log.Lines.ToArray());
        TextBox text=new TextBox {ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill,Text=report,BackColor=Paper,AccessibleName="Archive report"};layout.Controls.Add(text,0,1);
        FlowLayoutPanel bar=Flow();layout.Controls.Add(bar,0,2);
        Button folder=Btn("Show first archive",false,delegate{
            try{Process.Start("explorer.exe","/select,\""+log.Paths[0]+"\"");}catch(Exception ex){MessageBox.Show(owner,ex.Message);}
        });folder.Enabled=log!=null&&log.Paths.Count>0;bar.Controls.Add(folder);
        Button save=Btn("Save report…",false,delegate{
            using(SaveFileDialog d=new SaveFileDialog{FileName="MyD archive report.txt",Filter="Text file|*.txt",RestoreDirectory=true})if(d.ShowDialog(owner)==DialogResult.OK){
                try{File.WriteAllText(d.FileName,"MyD Converter "+ProductInfo.Version+Environment.NewLine+log.Summary+Environment.NewLine+Environment.NewLine+report+Environment.NewLine+Environment.NewLine+ProductInfo.Credit+Environment.NewLine,Encoding.UTF8);}catch(Exception ex){MessageBox.Show(owner,ex.Message);}
            }
        });save.Enabled=log!=null;bar.Controls.Add(save);
    }
}
}
