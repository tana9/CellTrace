# Third-party components

The MIT license in [LICENSE](LICENSE) applies to CellTrace's own code. It does not relicense third-party dependencies. The entries below describe the Windows x64 release at the package versions resolved here; review them again after updating dependencies.

| Runtime component | Version | Package license / source |
| --- | --- | --- |
| ClosedXML | 0.105.1 | [MIT, NuGet package](https://www.nuget.org/packages/ClosedXML/0.105.1) |
| ClosedXML.Parser | 2.0.0 | [MIT, NuGet package](https://www.nuget.org/packages/ClosedXML.Parser/2.0.0) |
| CommunityToolkit.Mvvm | 8.4.2 | [MIT, NuGet package](https://www.nuget.org/packages/CommunityToolkit.Mvvm/8.4.2); the package includes `License.md` and `ThirdPartyNotices.txt` |
| DocumentFormat.OpenXml / DocumentFormat.OpenXml.Framework | 3.5.1 | [MIT, Open XML SDK](https://github.com/dotnet/Open-XML-SDK/blob/3139fdfd27414548a41555f7848d5728f6e71a42/LICENSE) |
| ExcelNumberFormat | 1.2.0 | [MIT, NuGet package](https://www.nuget.org/packages/ExcelNumberFormat/1.2.0) |
| RBush.Signed | 4.0.0 | [MIT, NuGet package](https://www.nuget.org/packages/RBush.Signed/4.0.0) |
| SixLabors.Fonts | 1.0.0 | [Apache-2.0, this NuGet version](https://www.nuget.org/packages/SixLabors.Fonts/1.0.0) |
| Microsoft.Web.WebView2 SDK assemblies and loader | 1.0.4370.26 | [NuGet package](https://www.nuget.org/packages/Microsoft.Web.WebView2/1.0.4370.26); see its `LICENSE.txt` and `NOTICE.txt` |
| Microsoft.NETCore.App.Runtime.win-x64 | 11.0.0 | [MIT, NuGet package](https://www.nuget.org/packages/Microsoft.NETCore.App.Runtime.win-x64/11.0.0); the package includes `LICENSE.TXT` and `THIRD-PARTY-NOTICES.TXT` |
| Microsoft.WindowsDesktop.App.Runtime.win-x64 | 11.0.0 | [MIT, NuGet package](https://www.nuget.org/packages/Microsoft.WindowsDesktop.App.Runtime.win-x64/11.0.0); see its `LICENSE` and the [WPF upstream notices](https://github.com/dotnet/wpf/blob/v11.0.0/THIRD-PARTY-NOTICES.TXT) |

TypeScript is a development tool; its compiler is not shipped with CellTrace. Test and build tools are not listed as runtime dependencies. The Microsoft Edge WebView2 Runtime itself is not bundled. [Microsoft's WebView2 distribution guide](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/distribution) describes supported deployment.

**Binary redistribution:** this file is an inventory, not the full text of the dependencies' required notices. The locally built EXE is only the executable. Before independently distributing it, accompany it with the applicable full license, copyright, and third-party notice texts from the exact dependencies and runtime packs. A release ZIP can carry those notices while still having only one executable. See [the release checklist](docs/PUBLISHING.md).
