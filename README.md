# Subtitle Batch Renamer

A portable Windows app for giving video and subtitle files matching names in bulk. The app keeps each target file's extension, folder, and contents.

## Usage

1. Extract the release ZIP and run `SubtitleRenamer.exe`.
2. Drop files into both lists or use **Add files**.
3. Choose which side supplies the names. Match the two lists row by row. Use the arrows to adjust the order.
4. Review **New name**, then select **Rename files** and confirm.

The lists sort naturally when you add files, so episode 2 appears before episode 10. The app blocks unequal list sizes, duplicate destinations, and conflicting existing files. For example, copying the name of `Episode 02.mkv` to `sub2.srt` produces `Episode 02.srt`.

English is the default. The dropdown switches the interface to Korean, Japanese, Spanish, or Simplified Chinese.

## Build from source

On Windows with .NET Framework 4.x, open PowerShell in the repository and run:

```powershell
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
& $compiler /nologo /target:winexe /win32icon:SubtitleRenamer.ico /r:System.Windows.Forms.dll /r:System.Drawing.dll SubtitleRenamer.cs
```

Run the built-in checks with:

```powershell
$test = Start-Process .\SubtitleRenamer.exe -ArgumentList '--self-test' -Wait -PassThru
$test.ExitCode
```

An exit code of 0 indicates success.

