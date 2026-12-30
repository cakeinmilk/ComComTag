# Third-party software in ComComTag

## FFmpeg

ComComTag runs FFmpeg as a separate program to build audiobooks. FFmpeg is © the FFmpeg developers and is used under the GNU Lesser General Public License, version 3. The licence is in `ffmpeg\LICENSE.txt` in the app's folder.

- Version: n8.1.3-1018-g945159fc5b (LGPL, shared libraries), unmodified
- Built by: https://github.com/BtbN/FFmpeg-Builds (release autobuild-2026-11-30-12-45), which holds the build scripts and lists the libraries included
- Source code: https://github.com/FFmpeg/FFmpeg/commit/945159fc5b

FFmpeg's libraries are separate files, so you can replace them with your own build. FFmpeg is a trademark of Fabrice Bellard. ComComTag is not connected with or endorsed by the FFmpeg project.

## TagLib#

TagLibSharp 2.3.0, © the Mono Project and contributors, used under the GNU Lesser General Public License, version 2.1. It reads and writes MP3 tags. It is a separate file, `TagLibSharp.dll`, which you can replace.

- Source code: https://github.com/mono/taglib-sharp
- Licence: https://www.gnu.org/licenses/old-licenses/lgpl-2.1.html

## .NET, WPF and the .NET Community Toolkit

© .NET Foundation and contributors, used under the MIT licence.

- https://github.com/dotnet/runtime
- https://github.com/dotnet/wpf
- https://github.com/CommunityToolkit/dotnet

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
