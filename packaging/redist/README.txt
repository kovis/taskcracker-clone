Optional offline .NET Framework 4.8 redistributable for air-gapped PCs.

Download from Microsoft:
  https://dotnet.microsoft.com/download/dotnet-framework/net48
  (Offline installer: ndp48-x86-x64-allos-enu.exe)

Place the file here as:
  ndp48-x86-x64-allos-enu.exe

If present next to Setup.exe under redist\, TaskCrackerClone-Setup will use it
instead of downloading (~70 MB). Do not commit the .exe to git.
