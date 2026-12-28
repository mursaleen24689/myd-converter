using System;
using System.IO;
using System.Threading;
using Microsoft.Win32;
using System.Security.Cryptography;
using System.Text;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace MyD {
internal sealed class Licence:IDisposable {
    const string Key=@"Software\MyD Converter\Licence";
    static string ReadText(string name){return Registry.GetValue(@"HKEY_CURRENT_USER\"+Key,name,"") as string??"";}
    static void Store(string name,object value){using(var k=Registry.CurrentUser.CreateSubKey(Key)){k.SetValue(name,value);k.Flush();}}
    public static bool Full(out string name){return Activation.Validate(ReadText("Activation"),Activation.RequestCode,out name);}
    public static void Activate(string text){string name;if(!Activation.Validate(text,Activation.RequestCode,out name))throw new ArgumentException("This key is invalid or belongs to a different request code.");Store("Activation",text.Trim());}
    struct State{public int Used;public string Pending,Identity;}
    static State Read(){
        State s=new State();object blob=Registry.GetValue(@"HKEY_CURRENT_USER\"+Key,"Usage",null);if(blob==null)return s;
        string[] parts=Encoding.UTF8.GetString(ProtectedData.Unprotect((byte[])blob,null,DataProtectionScope.CurrentUser)).Split('\n');
        if(parts.Length!=3 || !int.TryParse(parts[0],out s.Used)||s.Used<0||s.Used>ProductInfo.TrialLimit)throw new InvalidDataException("Could not read the trial counter. Open Licence to activate.");
        s.Pending=parts[1];s.Identity=parts[2];return s;
    }
    static void Write(int used,string pending,string id){Store("Usage",ProtectedData.Protect(Encoding.UTF8.GetBytes(used+"\n"+pending+"\n"+id),null,DataProtectionScope.CurrentUser));}
    [StructLayout(LayoutKind.Sequential)]struct Info {public uint Attributes;public System.Runtime.InteropServices.ComTypes.FILETIME A,B,C;public uint Volume,SizeHigh,SizeLow,Links,IndexHigh,IndexLow;}
    [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)]static extern SafeFileHandle CreateFileW(string path,uint access,uint share,IntPtr security,uint mode,uint flags,IntPtr template);
    [DllImport("kernel32",SetLastError=true)]static extern bool GetFileInformationByHandle(SafeFileHandle h,out Info info);
    static string FileId(string path){using(var h=CreateFileW(Files.Wide(path),0,7,IntPtr.Zero,3,0,IntPtr.Zero)){Info i;if(h.IsInvalid||!GetFileInformationByHandle(h,out i))return "";return i.Volume+"-"+i.IndexHigh+"-"+i.IndexLow;}}
    static int Count(State s){return s.Used+(!string.IsNullOrEmpty(s.Identity)&&FileId(s.Pending)==s.Identity?1:0);}
    public static int Remaining(){string name;if(Full(out name))return int.MaxValue;return Math.Max(0,ProductInfo.TrialLimit-Count(Read()));}
    public static string StatusText(){try{string name;if(Full(out name))return "Registered to "+name+" · Unlimited conversions";return "Trial · "+Remaining()+" of "+ProductInfo.TrialLimit+" files remaining";}catch{return "Licence state unavailable · Open Licence";}}
    Mutex gate;int used;bool committed;
    public Licence(){
        string name;if(Full(out name))return;
        gate=new Mutex(false,@"Global\MyD-Meter-"+Activation.RequestCode);
        try{try{gate.WaitOne();}catch(AbandonedMutexException){}
            State s=Read();used=Count(s);if(!string.IsNullOrEmpty(s.Pending))Write(used,"","");
            if(used>=ProductInfo.TrialLimit)throw new InvalidOperationException("Trial limit reached. Open Licence to request or enter an activation key.");
        }catch{Dispose();throw;}
    }
    public void BeforeMove(string temp,string path){if(gate==null||committed)return;string id=FileId(temp);if(id=="")throw new IOException("Unable to track this output location. Choose a local folder.");Write(used,path,id);}
    public void Saved(){if(gate==null||committed)return;committed=true;Write(used+1,"","");}
    public void Dispose(){if(gate!=null){gate.ReleaseMutex();gate.Close();gate=null;}}
}
}
