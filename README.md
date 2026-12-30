# ComComTag

ComComTag tags and renames MP3 recordings of live shows, and joins them into audiobooks with chapters. It runs on Windows 10 (1809 or later) and Windows 11.

![The Tag page](packaging/store/1-tag.png)

## What it does

- **Tags and renames in one go.** Fill in the date, artists, show and venue, and see the new filename before you save. Existing files are never replaced.
- **Handles batches.** Select several files and change only what you need to. Anything you leave alone stays different in each file.
- **Uses your naming pattern.** The default is `{Date} - {Artist} - {Show} - {Location}`. It can also read details back out of filenames.
- **Remembers artists and venues** and suggests them as you type.
- **Adds covers** from a file, the clipboard or a public Instagram post.
- **Builds M4B audiobooks** with chapter marks, a cover and your choice of quality. Nothing else needs installing.

Your files stay on your PC. See the [privacy policy](PRIVACY.md).

## Upgrading from version 2

Your settings, artists and venues are imported the first time version 3 runs. The old settings file is left alone, so version 2 keeps working. You no longer need your own copy of FFmpeg.

## Building it

```powershell
powershell -ExecutionPolicy Bypass -File build\setup.ps1       # gets the .NET 10 SDK and FFmpeg, inside this folder
dotnet test
dotnet run --project src\ComComTag
powershell -ExecutionPolicy Bypass -File packaging\package.ps1  # makes the Store package and a portable zip in dist\
```

If you didn't have .NET installed before, use `.dotnet\dotnet.exe` instead of `dotnet`.

| Folder | What's in it |
| --- | --- |
| `src/ComComTag.Core` | Naming, tagging, audiobooks and downloads, with no user interface |
| `src/ComComTag` | The app (WPF) |
| `tests` | Tests for the core |
| `packaging` | Store package, logos and screenshots |

Set `COMCOMTAG_DATA` to a folder to run the app with separate settings. To publish a new version, see [Docs/store-release.md](Docs/store-release.md).

## Licences

ComComTag includes FFmpeg and TagLib#, both under the LGPL. See [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
