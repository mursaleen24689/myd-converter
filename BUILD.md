# Building on Windows

Use a fresh checkout, PowerShell 7, the .NET Framework 4.x C# compiler and Inno Setup 6.

1. Extract the NuGet package **Microsoft.NETFramework.ReferenceAssemblies.net35** version **1.0.3** into **net35**. Confirm that **net35/build/.NETFramework/v3.5/mscorlib.dll** exists.
2. Verify the portable release ZIP against **SHA256SUMS.txt**. Copy the contents of its **ZIP tools** folder into **vendor**. Keep **7za.exe**, **License.txt**, **readme.txt** and **7z2606-src.7z** together. The bundled 7-Zip utility has its own licence and corresponding source archive.
3. From the checkout directory run the following command.

```powershell
./build.ps1
```

Use the optional **-Net35**, **-Tools** and **-ISCC** parameters to override the reference folder, ZIP tools folder and Inno Setup compiler path. Use absolute paths.

The script builds the main app against the 3.5 references and includes a runtime configuration for .NET Framework 4. The standalone Office checker targets .NET Framework 4 directly. Collect the three unsigned binaries from **release**. Start with a fresh build directory for each build.

