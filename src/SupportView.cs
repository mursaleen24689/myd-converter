using System;
using System.Drawing;
using System.Windows.Forms;
using System.Diagnostics;
namespace MyD {
internal sealed partial class MainForm {
    readonly Label licenceSummary=new Label();
    Control CreditBlock(bool dark){
        return new Label{Text=ProductInfo.Credit,UseMnemonic=false,Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,ForeColor=dark&&!hc?Color.White:Ink,Font=new Font("Segoe UI",9)};
    }
    void RefreshLicence(){licenceSummary.Text=Licence.StatusText();}
    void ShowLicence(){ShowSupport(2);}
    void HelpPage(){ShowSupport(0);}
    void ShowSupport(int page){
        using(var f=new Form{Text="MyD Converter support",ClientSize=new Size(650,470),MinimumSize=new Size(575,480),StartPosition=FormStartPosition.CenterParent,Icon=Icon,Font=Font}){
            var host=Table(1,3);host.Padding=new Padding(12);host.RowStyles.Add(new RowStyle(SizeType.Percent,100));host.RowStyles.Add(new RowStyle(SizeType.Absolute,44));host.RowStyles.Add(new RowStyle(SizeType.Absolute,48));f.Controls.Add(host);
            var tabs=new TabControl{Dock=DockStyle.Fill};host.Controls.Add(tabs,0,0);
            string[] names={"Help","About","Licence"};foreach(string s in names)tabs.TabPages.Add(new TabPage(s){Padding=new Padding(10)});
            string help="Convert files\r\nAdd files or drag a folder onto the queue. Tick Include subfolders first to include nested folders. Select the PDF destination, then Convert to PDF.\r\n\r\nExcel and Word\r\nChoose one PDF per workbook or visible sheet. Print areas are respected. Word recovery repairs a temporary copy. Select a failed Word row and open Details for retry options.\r\n\r\nArchives\r\nUse Archives to select ZIP or RAR, grouping, compression and integrity testing. RAR uses installed WinRAR. Existing files receive numbered names.\r\n\r\nActivation and support\r\nThe trial allows 10 successfully converted files. Open Licence to request an unlimited key. Open Diagnostics to review or save local error records. No automatic reports are sent.";
            string about="MyD Converter "+ProductInfo.Version+"\r\nBulk Word and Excel to PDF\r\n\r\nFiles are converted locally using Microsoft Word or Excel. ZIP creation uses 7-Zip. RAR creation requires a separate installation of WinRAR.\r\n\r\nFor activation, copy your request code from the Licence tab and contact your software provider privately.";
            for(int i=0;i<2;i++)tabs.TabPages[i].Controls.Add(new TextBox{Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical,BackColor=Paper,Text=i==0?help:about});
            var l=Table(1,6);tabs.TabPages[2].Controls.Add(l);
            foreach(int n in new int[]{34,42,32,38,0,40})l.RowStyles.Add(n==0?new RowStyle(SizeType.Percent,100):new RowStyle(SizeType.Absolute,n));
            var state=LabelOf(Licence.StatusText(),11,true);state.UseMnemonic=false;l.Controls.Add(state,0,0);
            l.Controls.Add(LabelOf("Send your request code privately to your software provider. The key unlocks unlimited conversions for this Windows account on this PC.",9,false),0,1);
            var code=new TextBox{ReadOnly=true,Dock=DockStyle.Top,Text=Activation.RequestCode,AccessibleName="Request code"};l.Controls.Add(code,0,2);
            var row=Flow();l.Controls.Add(row,0,3);row.Controls.Add(Btn("Copy request code",false,delegate{Clipboard.SetText(code.Text);}));
            var token=new TextBox{Multiline=true,Dock=DockStyle.Fill,ScrollBars=ScrollBars.Vertical,AccessibleName="Activation key",MaxLength=2048};l.Controls.Add(token,0,4);
            l.Controls.Add(Btn("Activate pasted key",true,delegate{try{Licence.Activate(token.Text);token.Clear();state.Text=Licence.StatusText();RefreshLicence();}catch(Exception e){MessageBox.Show(f,e.Message,"Licence");}}),0,5);
            var actions=Flow();host.Controls.Add(actions,0,1);actions.Controls.Add(Btn("Diagnostics and support…",false,delegate{Diagnostics.Show(f);}));actions.Controls.Add(Btn("Close",false,delegate{f.Close();}));
            host.Controls.Add(CreditBlock(false),0,2);tabs.SelectedIndex=page;f.ShowDialog(this);
        }
    }
}
}
