# Releasing ComComTag in the Microsoft Store

Microsoft signs the package when it goes through the Store, so no certificate is needed.

## Once only

1. In Partner Center, create a new **MSIX or PWA app** and reserve the name **ComComTag**.
2. Open **Product management > Product identity** and compare it with `packaging/AppxManifest.xml`. The Store rejects the package if these don't match exactly:

   | Partner Center | AppxManifest.xml | Set to |
   | --- | --- | --- |
   | Package/Identity/Name | `Identity Name` | `cakeinmilk.ComComTag` (a guess until the name is reserved) |
   | Package/Identity/Publisher | `Identity Publisher` | `CN=F4DD84C2-EA34-4775-A082-08ADBF5299E1` |
   | Package/Properties/PublisherDisplayName | `PublisherDisplayName` | `cakeinmilk` |

3. Make sure <https://github.com/cakeinmilk/ComComTag/blob/main/PRIVACY.md> opens. The Store needs a public privacy policy, and the app links to it.

## Every release

1. Raise `Version` in `Directory.Build.props`. Each upload must be higher than the last.
2. Run `packaging\package.ps1`, or download the package from the **Build** workflow run on GitHub.
3. Upload `dist\ComComTag-x.y.z-store.msix` and submit.

## Submission answers

- **Category:** Music, or Multimedia design
- **Price:** your choice
- **Privacy policy:** <https://github.com/cakeinmilk/ComComTag/blob/main/PRIVACY.md>
- **Does it access, collect or transmit personal information?** No. The privacy policy covers the Instagram download.
- **Restricted capability, runFullTrust:** "ComComTag is a desktop (WPF) app. It needs full trust to read, tag and rename the MP3 files in folders the user opens, and to run its bundled copy of FFmpeg, which builds the audiobooks."
- **Notes for testers:** "No account is needed. Open any folder of MP3s. On the Tag page, select files, fill in the details and save. On the Audiobook page, add MP3s as chapters, enter an album name and choose Build audiobook. FFmpeg (LGPL) is included in the package and runs as a separate process."
- **Screenshots:** `packaging/store/`
- **Store logo:** `packaging/store/logo-300.png`

## Listing text

**Short description**

Tag and rename MP3 recordings of live shows, and turn them into audiobooks with chapters.

**Description**

ComComTag tidies up recordings of live shows. Open a folder, fill in the date, artist, show and venue, and it writes the tags and renames the files to match, all in one go.

Work on one file or a whole batch. When files differ, change only what you need to and the rest stays as it is. You see the new filenames before you save, and existing files are never replaced.

When you're done, join the recordings into a single M4B audiobook with chapter marks and a cover, ready for Apple Books and most audiobook players. Everything it needs is included.

Your recordings stay on your PC. There is no account and no tracking.

**Features**

- Tag and rename MP3s in one step, singly or in batches
- Choose your own filename pattern and date format
- Several artists per recording
- Read details back out of existing filenames
- Suggestions for artists and venues you've used before
- Add covers from a file or the clipboard
- Build M4B audiobooks with accurate chapters, from 64k to 320k
- Light and dark themes

**Search terms:** mp3 tag, id3, rename mp3, audiobook, m4b, chapters, live recordings

## About the Instagram download

The Store version keeps this button (decided 30 December 2026). It's the part most likely to raise questions in certification, because Instagram's terms restrict automated downloads. The listing text above leaves it out, and the button doesn't use Instagram's logo. If a reviewer objects, remove the button from `src/ComComTag/Views/CoverEditor.xaml` and its paragraph from `HelpPage.xaml`. Choosing, dragging and pasting pictures all still work.
