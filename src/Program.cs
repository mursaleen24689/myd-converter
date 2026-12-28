using System;
using System.Reflection;
using System.Windows.Forms;
[assembly: AssemblyTitle("MyD Converter")]
[assembly: AssemblyProduct("MyD Converter")]
[assembly: AssemblyCompany("MyD Converter")]
[assembly: AssemblyVersion("1.2.1.0")]
[assembly: AssemblyFileVersion("1.2.1.0")]

namespace MyD {
internal static class Program {
    [STAThread]
    static void Main(string[] args) {
        if(args.Length==1 && args[0]=="--office-worker") { Office.Worker(); return; }
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.ThreadException+=delegate(object sender,System.Threading.ThreadExceptionEventArgs e){Diagnostics.Record("UserInterface",e.Exception);MessageBox.Show("MyD recorded an application error. Open Help and select Diagnostics for the report.");};
        AppDomain.CurrentDomain.UnhandledException+=delegate(object sender,UnhandledExceptionEventArgs e){Diagnostics.Record("Unexpected",e.ExceptionObject as Exception);};

        Application.Run(new MainForm(args));
    }
}
}
