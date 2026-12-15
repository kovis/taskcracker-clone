# Contributing

Issues and PRs are welcome.

## Build

```powershell
.\build.ps1
```

Requires Windows x64, Classic Outlook interop (GAC or `lib\`), .NET Framework 4.8 targeting via `csc`.

## Guidelines

- Keep the add-in **per-user** (`%LOCALAPPDATA%`, HKCU) — no admin install path  
- Do not commit `bin/`, `dist/`, or secrets  
- UI strings: add both EN and RU in `Services\I18n.cs`  
- Before a release: `packaging\Build-Release.ps1` + GitHub Release with Setup.exe  

## Contact

hello@kovis.app · https://kovis.app/  
