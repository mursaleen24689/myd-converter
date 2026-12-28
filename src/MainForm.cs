using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace MyD {
internal sealed partial class MainForm : Form {
    static readonly bool hc=SystemInformation.HighContrast;
    static readonly Color Ink=hc?SystemColors.WindowText:Color.FromArgb(22,49,58);
    static readonly Color Muted=hc?SystemColors.WindowText:Color.FromArgb(74,94,102);
    static readonly Color Paper=SystemColors.Window;
    static readonly Color Ground=hc?Paper:Color.FromArgb(241,245,245);
    static readonly Color Accent=hc?SystemColors.Highlight:Color.FromArgb(0,105,92);
    readonly List<Entry> entries=new List<Entry>();
    readonly Dictionary<string,Entry> byPath=new Dictionary<string,Entry>(StringComparer.OrdinalIgnoreCase);
    readonly ListView queue=new ListView();
    readonly Label empty=new Label(),status=new Label(), pathLabel=new Label(),countLabel=new Label();
    readonly CheckBox recurse=new CheckBox();
    readonly ComboBox dest=new ComboBox(),mode=new ComboBox(),recovery=new ComboBox();
    readonly ProgressBar progress=new ProgressBar();
    readonly Panel queueBody=new Panel();
    Button add,addFolder,remove,clear,details,browse,convert,stop;
    Control settings;
    readonly ToolTip tips=new ToolTip();
    bool busy, opening;
    volatile bool stopRequested;
    string chosen="";
    public MainForm(string[] args) {
        Text="MyD Converter"; Icon=Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        AutoScaleMode=AutoScaleMode.Dpi; AutoScaleDimensions=new SizeF(96,96);
        Font=new Font("Segoe UI",9.5f); ForeColor=Ink; BackColor=Ground;
        StartPosition=FormStartPosition.CenterScreen; MinimumSize=new Size(740,550); ClientSize=new Size(930,610);
        KeyPreview=true; AllowDrop=true;
        TableLayoutPanel shell=Table(1,3); shell.BackColor=Ground;
        shell.RowStyles.Add(new RowStyle(SizeType.Absolute,116)); shell.RowStyles.Add(new RowStyle(SizeType.Percent,100)); shell.RowStyles.Add(new RowStyle(SizeType.Absolute,81));
        Controls.Add(shell);
        TableLayoutPanel head=Table(3,2); head.BackColor=hc?SystemColors.Window:Color.FromArgb(16,55,63); head.Padding=new Padding(19,5,15,6);
        head.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,87)); head.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100)); head.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        head.RowStyles.Add(new RowStyle(SizeType.Percent,100)); head.RowStyles.Add(new RowStyle(SizeType.Absolute,43));
        Bitmap artwork=new Bitmap(typeof(MainForm),"logo.jpg");
        PictureBox logo=new PictureBox {Image=artwork,SizeMode=PictureBoxSizeMode.Zoom,Dock=DockStyle.Fill,Margin=new Padding(0,2,12,2),AccessibleName="MyD Converter logo"};
        logo.Disposed+=delegate { artwork.Dispose(); };
        head.Controls.Add(logo,0,0); head.SetRowSpan(logo,2);
        TableLayoutPanel brand=Table(1,2); brand.RowStyles.Add(new RowStyle(SizeType.Percent,60)); brand.RowStyles.Add(new RowStyle(SizeType.Percent,40));
        Label title=LabelOf("MyD Converter",20,true); title.ForeColor=hc?Ink:Color.White; title.TextAlign=ContentAlignment.BottomLeft;
        Label sub=LabelOf("Batch Word and Excel to PDF",10,false); sub.ForeColor=hc?Ink:Color.FromArgb(188,220,217); sub.TextAlign=ContentAlignment.TopLeft;
        brand.Controls.Add(title,0,0); brand.Controls.Add(sub,0,1); head.Controls.Add(brand,1,0);
        FlowLayoutPanel navigation=Flow(); navigation.Dock=DockStyle.None; navigation.Anchor=AnchorStyles.Right; navigation.AutoSize=true;
        navigation.Controls.Add(Btn("&Help",false,delegate { HelpPage(); }));
        navigation.Controls.Add(Btn("A&bout",false,delegate { ShowSupport(1); }));
        navigation.Controls.Add(Btn("L&icence",false,delegate { ShowLicence(); }));
        head.Controls.Add(navigation,2,0);
        Control credit=CreditBlock(true);head.Controls.Add(credit,1,1);head.SetColumnSpan(credit,2);shell.Controls.Add(head,0,0);
        TableLayoutPanel body=Table(2,1); body.Padding=new Padding(14,14,14,12); body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100)); body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,267));
        shell.Controls.Add(body,0,1);
        TableLayoutPanel left=Table(1,5); left.BackColor=Paper; left.Margin=new Padding(0,0,12,0); left.Padding=new Padding(14,10,14,10);
        foreach(int h in new int[]{34,44,28}) left.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
        left.RowStyles.Add(new RowStyle(SizeType.Percent,100)); left.RowStyles.Add(new RowStyle(SizeType.Absolute,39));
        body.Controls.Add(left,0,0);
        TableLayoutPanel queueTitle=Table(2,1); queueTitle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));queueTitle.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,102));
        queueTitle.Controls.Add(LabelOf("File queue",15,true),0,0); countLabel.Dock=DockStyle.Fill; countLabel.TextAlign=ContentAlignment.MiddleRight; countLabel.ForeColor=Muted;
        queueTitle.Controls.Add(countLabel,1,0); left.Controls.Add(queueTitle,0,0);
        FlowLayoutPanel actions=Flow(); add=Btn("&Add files…",true,delegate { PickFiles(); }); addFolder=Btn("Add &folder…",false,delegate { PickFolder(); });
        actions.Controls.Add(add); actions.Controls.Add(addFolder); left.Controls.Add(actions,0,1);
        recurse.Text="Include subfolders when adding a folder"; recurse.Dock=DockStyle.Fill; recurse.Margin=new Padding(1,0,0,1); recurse.AutoSize=true;
        left.Controls.Add(recurse,0,2);
        queueBody.Dock=DockStyle.Fill; queueBody.Margin=new Padding(0,3,0,3);
        queue.Dock=DockStyle.Fill; queue.View=View.Details; queue.FullRowSelect=true; queue.HideSelection=false; queue.ShowItemToolTips=true; queue.MultiSelect=true;
        queue.BorderStyle=BorderStyle.FixedSingle; queue.AccessibleName="File queue";
        queue.Columns.Add("File name",220);queue.Columns.Add("Type",58);queue.Columns.Add("Status",70);
        queueBody.Controls.Add(queue);
        empty.Text="Drop Word or Excel files here\r\n\r\nYou can also add a whole folder."; empty.TextAlign=ContentAlignment.MiddleCenter;empty.ForeColor=Muted;empty.BackColor=Ground;
        empty.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left|AnchorStyles.Right;
        queueBody.Controls.Add(empty); empty.BringToFront(); empty.DoubleClick+=delegate { if(!busy && !opening) PickFiles(); };
        left.Controls.Add(queueBody,0,3);
        FlowLayoutPanel rowTools=Flow(); details=Btn("&Details",false,delegate { Details(); }); remove=Btn("&Remove",false,delegate { RemoveRows(false); }); clear=Btn("C&lear",false,delegate { RemoveRows(true); });
        rowTools.Controls.Add(details);rowTools.Controls.Add(remove);rowTools.Controls.Add(clear);left.Controls.Add(rowTools,0,4);
        TableLayoutPanel options=Table(1,11); settings=options; options.BackColor=Paper;options.Padding=new Padding(14,8,14,8);
        foreach(int h in new int[]{34,24,30,33,26,31,27,31,43,38}) options.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
        options.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        Panel settingsScroll=new Panel {Dock=DockStyle.Fill,AutoScroll=true,BackColor=Paper,Margin=Padding.Empty};
        options.Dock=DockStyle.Top;options.Height=333;settingsScroll.Controls.Add(options);body.Controls.Add(settingsScroll,1,0);
        options.Controls.Add(LabelOf("PDF settings",15,true),0,0);
        options.Controls.Add(LabelOf("Save PDFs to",10,true),0,1);
        Combo(dest,"Save PDFs to","Each file’s original folder","A folder I choose"); options.Controls.Add(dest,0,2);
        TableLayoutPanel where=Table(2,1);where.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));where.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,78));
        pathLabel.Text="Original folders";pathLabel.AutoEllipsis=true;pathLabel.ForeColor=Muted;pathLabel.Dock=DockStyle.Fill;pathLabel.TextAlign=ContentAlignment.MiddleLeft;
        browse=Btn("&Browse…",false,delegate { ChooseDestination(); });browse.Dock=DockStyle.Fill;browse.Margin=new Padding(0,1,0,4);
        where.Controls.Add(pathLabel,0,0);where.Controls.Add(browse,1,0);options.Controls.Add(where,0,3);
        options.Controls.Add(LabelOf("Excel output",10,true),0,4); Combo(mode,"Excel output","One PDF per workbook","One PDF per visible sheet");options.Controls.Add(mode,0,5);
        options.Controls.Add(LabelOf("If a Word file fails",10,true),0,6);Combo(recovery,"If a Word file fails","Show the error","Repair a copy and retry","Repair and rebuild as DOCX"); recovery.SelectedIndex=1;options.Controls.Add(recovery,0,7);
        Label note=LabelOf("Recovery uses a temporary copy. Your original file keeps its name and format.",9,false);note.ForeColor=Muted;options.Controls.Add(note,0,8);
        options.Controls.Add(ArchiveControls(),0,9);
        TableLayoutPanel footer=Table(3,2);footer.Padding=new Padding(18,8,18,9);footer.BackColor=Paper;
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,106));footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,154));
        footer.RowStyles.Add(new RowStyle(SizeType.Percent,100));footer.RowStyles.Add(new RowStyle(SizeType.Absolute,13));shell.Controls.Add(footer,0,2);
        TableLayoutPanel messages=Table(1,2);messages.RowStyles.Add(new RowStyle(SizeType.Percent,56));messages.RowStyles.Add(new RowStyle(SizeType.Percent,44));footer.Controls.Add(messages,0,0);
        status.Text="Add files to start.";status.Dock=DockStyle.Fill;status.AutoEllipsis=true;status.UseMnemonic=false;status.TextAlign=ContentAlignment.BottomLeft;status.AccessibleName="Conversion status";messages.Controls.Add(status,0,0);
        licenceSummary.Dock=DockStyle.Fill;licenceSummary.TextAlign=ContentAlignment.TopLeft;licenceSummary.AutoEllipsis=true;licenceSummary.UseMnemonic=false;licenceSummary.ForeColor=Muted;licenceSummary.AccessibleName="Licence status";messages.Controls.Add(licenceSummary,0,1);
        stop=Btn("Stop after file",false,delegate { RequestStop(); });stop.Anchor=AnchorStyles.Right;stop.AutoSize=false;stop.Width=102;stop.Visible=false;footer.Controls.Add(stop,1,0);
        convert=Btn("&Convert to PDF",true,delegate { BeginRun(new List<Entry>(entries),false,recovery.SelectedIndex); });convert.Dock=DockStyle.Fill;convert.Margin=new Padding(8,3,0,4); footer.Controls.Add(convert,2,0);
        progress.Dock=DockStyle.Fill;progress.Margin=new Padding(0,3,0,1);footer.Controls.Add(progress,0,1);footer.SetColumnSpan(progress,3);
        dest.SelectedIndexChanged+=delegate { ShowDestination(); if(dest.SelectedIndex==1 && chosen=="") ChooseDestination(); };
        queue.SelectedIndexChanged+=delegate { UpdateButtons(); };queue.DoubleClick+=delegate { Details(); };
        queueBody.SizeChanged+=delegate { int gap=Math.Max(3,queue.Font.Height/3); int y=queue.Font.Height+gap*2;
            empty.Bounds=new Rectangle(gap,y,Math.Max(1,queueBody.Width-gap*2),Math.Max(1,queueBody.Height-y-gap)); };
        queue.ClientSizeChanged+=delegate { SizeColumns(); };
        DragEnter+=delegate(object sender,DragEventArgs e) { e.Effect=!busy&&!opening&&e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None; };
        DragDrop+=delegate(object sender,DragEventArgs e) { if(!busy&&!opening) AddPaths((string[])e.Data.GetData(DataFormats.FileDrop),""); };
        KeyDown+=delegate(object sender,KeyEventArgs e) { if(!busy&&!opening && e.Control && e.KeyCode==Keys.O) { e.Handled=true; PickFiles(); } else if(queue.Focused && e.KeyCode==Keys.Delete) RemoveRows(false); else if(queue.Focused && e.KeyCode==Keys.Enter) Details(); else if(e.KeyCode==Keys.F1) HelpPage(); };
        FormClosing+=delegate(object sender,FormClosingEventArgs e) {
            if(busy) { RequestStop();e.Cancel=true; }
        };
        Shown+=delegate { SizeColumns(); if(args.Length>0) AddPaths(args,""); };
        ShowDestination(); UpdateButtons(); RefreshLicence();
    }
    static TableLayoutPanel Table(int cols,int rows) {
        TableLayoutPanel p=new TableLayoutPanel {ColumnCount=cols,RowCount=rows,Dock=DockStyle.Fill,Margin=Padding.Empty,Padding=Padding.Empty};
        if(rows==1) p.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        return p;
    }
    static FlowLayoutPanel Flow() { return new FlowLayoutPanel{ Dock=DockStyle.Fill,WrapContents=false,Margin=Padding.Empty,Padding=Padding.Empty}; }
    static Label LabelOf(string text,float size,bool bold) { return new Label {Text=text,UseMnemonic=false,Font=new Font("Segoe UI",size,bold?FontStyle.Bold:FontStyle.Regular),Dock=DockStyle.Fill,Margin=Padding.Empty,TextAlign=ContentAlignment.MiddleLeft,ForeColor=Ink}; }
    static Button Btn(string text,bool primary,EventHandler click) {
        Button b=new Button { Text=text,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,MinimumSize=new Size(60,30),Padding=new Padding(8,1,8,1),Margin=new Padding(0,3,6,2),FlatStyle=FlatStyle.Flat,
            BackColor=primary?Accent:Paper,ForeColor=primary?(hc?SystemColors.HighlightText:Color.White):Ink,UseVisualStyleBackColor=false,Cursor=Cursors.Hand};
        b.FlatAppearance.BorderColor=hc?Ink:(primary?Accent:Color.FromArgb(190,203,205));b.Click+=click; return b;
    }
    static void Combo(ComboBox c,string title,params string[] items) { c.AccessibleName=title;c.DropDownStyle=ComboBoxStyle.DropDownList;c.Items.AddRange(items);c.SelectedIndex=0;c.Dock=DockStyle.Top;c.Margin=new Padding(0,1,0,0); }
    void SizeColumns() {
        int statusWidth=Math.Max(86,queue.Font.Height*5),typeWidth=statusWidth*2/3;
        queue.Columns[1].Width=typeWidth;queue.Columns[2].Width=statusWidth;
        queue.Columns[0].Width=Math.Max(85,queue.ClientSize.Width-typeWidth-statusWidth-SystemInformation.VerticalScrollBarWidth-5);
    }
    void SetStatus(string value) { status.Text=value;tips.SetToolTip(status,value); }
    void UpdateButtons() {
        bool idle=!busy&&!opening;add.Enabled=addFolder.Enabled=recurse.Enabled=settings.Enabled=idle;
        remove.Enabled=idle && queue.SelectedItems.Count>0;details.Enabled=idle && queue.SelectedItems.Count==1;clear.Enabled=convert.Enabled=idle && entries.Count>0;
        countLabel.Text=entries.Count+" "+(entries.Count==1?"file":"files");empty.Visible=entries.Count==0; stop.Visible=busy;
    }
    void ShowDestination() { bool custom=dest.SelectedIndex==1;pathLabel.Text=custom?(chosen==""?"Choose a folder":chosen):"Original folders"; tips.SetToolTip(pathLabel,pathLabel.Text); }
    string BrowseFolder(string prompt,string initial) {
        using(FolderBrowserDialog d=new FolderBrowserDialog()) { d.Description=prompt; if(initial!="") d.SelectedPath=initial; return d.ShowDialog(this)==DialogResult.OK?d.SelectedPath:""; }
    }
    void ChooseDestination() {
        string folder=BrowseFolder("Choose the folder for your PDFs.",chosen);
        if(folder!="") {chosen=folder;dest.SelectedIndex=1;} else if(chosen=="") dest.SelectedIndex=0;
        ShowDestination();
    }
    void PickFolder() { string p=BrowseFolder("Add Word and Excel files from this folder.","");if(p!="") AddPaths(new string[]{p},""); }
    void PickFiles() {
        using(OpenFileDialog dlg=new OpenFileDialog()) {
            dlg.Title="Add Word or Excel files";dlg.Multiselect=true;dlg.RestoreDirectory=true;
            string w=Files.Patterns(Files.WordTypes),x=Files.Patterns(Files.ExcelTypes);
            dlg.Filter="Supported documents and workbooks|"+w+";"+x+"|Word documents|"+w+"|Excel workbooks and tables|"+x+";*.xml;*.html;*.htm;*.txt|Open any file with Word (*.*)|*.*|Open any file with Excel (*.*)|*.*";
            if(dlg.ShowDialog(this)==DialogResult.OK) AddPaths(dlg.FileNames,dlg.FilterIndex==2||dlg.FilterIndex==4?"Word":dlg.FilterIndex==3||dlg.FilterIndex==5?"Excel":"");
        }
    }
    void AddPaths(string[] paths,string hint) {
        if(busy||opening) return;
        opening=true;bool deep=recurse.Checked;UpdateButtons(); SetStatus("Reading the files…");
        Thread worker=new Thread(delegate() {
            List<Entry> found=new List<Entry>();List<string> errors=new List<string>();int unsupported=0;
            foreach(string raw in paths) try {
                string p=Files.Full(raw);
                if(Files.DirectoryExists(p)) { foreach(string file in Files.Scan(p,deep,errors)) found.Add(new Entry(file,Files.Kind(file)){AddedFolder=p}); }
                else {
                    string k=hint==""?Files.Kind(p):hint;
                    if(k!="" && !Files.Name(p).StartsWith("~$") && Files.Ext(p)!=".pdf") found.Add(new Entry(p,k)); else unsupported++;
                }
            } catch(Exception ex) {errors.Add(ex.Message);}
            if(IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke((MethodInvoker)delegate {
                int added=0; queue.BeginUpdate();
                foreach(Entry e in found) {
                    if(byPath.ContainsKey(e.Path)) continue;
                    e.Row=new ListViewItem(new string[]{Files.Name(e.Path),e.Kind,e.Status}); e.Row.Tag=e;e.Row.ToolTipText=e.Path;
                    entries.Add(e);byPath.Add(e.Path,e);queue.Items.Add(e.Row);added++;
                }
                queue.EndUpdate();opening=false;UpdateButtons();
                string s=added+" added"; if(found.Count>added) s+=" · "+(found.Count-added)+" already in queue"; if(unsupported>0) s+=" · "+unsupported+" unsupported";
                if(errors.Count>0) s+=" · "+errors.Count+" reading error(s)"; SetStatus(s+".");
                if(errors.Count>0) MessageBox.Show(this,errors[0],"Could not read part of the selection",MessageBoxButtons.OK,MessageBoxIcon.Information);
            }); } catch(InvalidOperationException) { }
        });worker.IsBackground=true;worker.Start();
    }
    void RemoveRows(bool all) {
        if(busy||opening) return;
        if(all) { entries.Clear();byPath.Clear();queue.Items.Clear(); }
        else { List<ListViewItem> selected=new List<ListViewItem>();foreach(ListViewItem row in queue.SelectedItems) selected.Add(row);
            foreach(ListViewItem row in selected) { Entry e=(Entry)row.Tag;entries.Remove(e);byPath.Remove(e.Path);queue.Items.Remove(row); } }
        UpdateButtons();SetStatus(entries.Count==0?"Add files to start.":"Ready to convert."); progress.Value=0;
    }
    void RefreshRow(Entry e) {
        e.Row.SubItems[2].Text=e.Status;e.Row.ToolTipText=e.Path+(e.Detail==""?"":Environment.NewLine+e.Detail);
        e.Row.ForeColor=hc?Ink:e.Status=="Done"?Accent:e.Status=="Failed"||e.Status=="Partial"?Color.FromArgb(145,60,25):Ink;
    }
    void BeginRun(List<Entry> batch,bool force,int repair) {
        if(busy||opening||batch.Count==0) return;
        try{if(Licence.Remaining()==0){ShowLicence();return;}}catch{ShowLicence();return;}
        string outDir=dest.SelectedIndex==0?"":chosen;
        if(dest.SelectedIndex==1 && (outDir==""||!Files.DirectoryExists(outDir))) {ChooseDestination();return;}
        bool split=mode.SelectedIndex==1;
        busy=true;stopRequested=false;stop.Enabled=true; progress.Value=0;progress.Maximum=batch.Count;UpdateButtons();SetStatus("Starting conversion…");
        foreach(Entry e in batch) { e.Status="Queued";e.Detail="";e.Outputs.Clear();RefreshRow(e); }
        Thread thread=new Thread(delegate() {
            int complete=0,pdfs=0,issues=0,processed=0;
            try {
                using(RenderSession session=new RenderSession()) {
                    foreach(Entry item in batch) {
                        if(stopRequested || Licence.Remaining()==0) break;
                        Entry e=item;string prefix=(processed+1)+" of "+batch.Count+" · "+Files.Name(e.Path);
                        Invoke((MethodInvoker)delegate {e.Status="Converting";RefreshRow(e);e.Row.EnsureVisible(); SetStatus(prefix);});
                        session.Run(e,outDir==""?Files.Folder(e.Path):outDir,split,repair,force,delegate(string m){BeginInvoke((MethodInvoker)delegate{SetStatus(prefix+" · "+m);});});
                        if(e.Status=="Done") complete++;else issues++;
                        pdfs+=e.Outputs.Count;processed++;
                        Invoke((MethodInvoker)delegate{RefreshRow(e); progress.Value=processed;});
                    }
                }
            } catch(Exception ex) { string why=ex.Message; Invoke((MethodInvoker)delegate {MessageBox.Show(this,why,"Batch interrupted");}); }
            Invoke((MethodInvoker)delegate {
                foreach(Entry e in batch) if(e.Status=="Queued"||e.Status=="Converting"){e.Status="Stopped";RefreshRow(e);}
                busy=false;UpdateButtons();
                string msg=(processed<batch.Count?"Stopped. ":"Finished. ")+pdfs+" PDF"+(pdfs==1?"":"s")+" saved · "+complete+" file"+(complete==1?"":"s")+" completed";
                if(issues>0) msg+=" · "+issues+" need attention. Select Details";
                if(archiveOptions.Automatic && !stopRequested && pdfs>0) StartArchives(batch,outDir,msg);
                else SetStatus(msg+".");
                RefreshLicence();
            });
        });thread.IsBackground=true;thread.Start();
    }
    void Details() {
        if(busy||opening||queue.SelectedItems.Count!=1) return;
        Entry e=(Entry)queue.SelectedItems[0].Tag;
        using(Form f=new Form()) {
            f.Text="File details";f.StartPosition=FormStartPosition.CenterParent;f.AutoScaleMode=AutoScaleMode.Dpi;f.AutoScaleDimensions=new SizeF(96,96);f.Font=Font;f.Icon=Icon;f.MinimizeBox=false;f.MaximizeBox=false;f.MinimumSize=new Size(580,325);f.ClientSize=new Size(640,365);
            TableLayoutPanel panel=Table(1,4);panel.Padding=new Padding(14);f.Controls.Add(panel);
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute,40));panel.RowStyles.Add(new RowStyle(SizeType.Percent,100));panel.RowStyles.Add(new RowStyle(SizeType.Absolute,46));panel.RowStyles.Add(new RowStyle(SizeType.Absolute,44));panel.Controls.Add(CreditBlock(false),0,3);
            panel.Controls.Add(LabelOf(e.Status+" · "+Files.Name(e.Path),12,true),0,0);
            TextBox body=new TextBox {ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill,BackColor=Paper,Text="Source\r\n"+e.Path+(e.Detail==""?"":"\r\n\r\n"+e.Detail)+(e.Outputs.Count==0?"":"\r\n\r\nSaved PDFs\r\n"+string.Join("\r\n",e.Outputs.ToArray()))};
            panel.Controls.Add(body,0,1);body.SelectionStart=0;body.SelectionLength=0;
            FlowLayoutPanel buttons=Flow();panel.Controls.Add(buttons,0,2);
            int retry=0;
            if(e.Outputs.Count>0) buttons.Controls.Add(Btn("Open PDF folder",false,delegate{try{ Process.Start("explorer.exe","\""+Files.Folder(e.Outputs[0])+"\""); }catch(Exception ex){MessageBox.Show(f,ex.Message);} }));
            if(e.Kind=="Word" && (e.Status=="Failed"||e.Status=="Partial")) {
                buttons.Controls.Add(Btn("Retry with repair",false,delegate {retry=1;f.Close();}));
                buttons.Controls.Add(Btn("Retry as DOCX",false,delegate {retry=2;f.Close();}));
            }
            Button close=Btn("Close",false,delegate { f.Close(); });buttons.Controls.Add(close);f.CancelButton=close;f.ShowDialog(this);
            if(retry>0) BeginRun(new List<Entry>{e},true,retry);
        }
    }
}
}
