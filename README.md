[![License](https://img.shields.io/github/license/SkyCD/SkyCD.Plugin.Metadata.Office?style=flat-square)](LICENSE)
[![Latest release](https://img.shields.io/github/v/release/SkyCD/SkyCD.Plugin.Metadata.Office?style=flat-square)](https://github.com/SkyCD/SkyCD.Plugin.Metadata.Office/releases)
[![Build status](https://img.shields.io/github/actions/workflow/status/SkyCD/SkyCD.Plugin.Metadata.Office/plugin-tests.yml?branch=main&style=flat-square)](https://github.com/SkyCD/SkyCD.Plugin.Metadata.Office/actions/workflows/plugin-tests.yml?branch=main)
[![Downloads](https://img.shields.io/github/downloads/SkyCD/SkyCD.Plugin.Metadata.Office/total?style=flat-square)](https://github.com/SkyCD/SkyCD.Plugin.Metadata.Office/releases)
[![SkyCD v3.0+](https://img.shields.io/badge/SkyCD-v3.0%2B-blue?style=flat-square)](https://github.com/SkyCD/SkyCD/releases)

# Microsoft Office Document Metadata

SkyCD reads the details your [Word](https://www.microsoft.com/en-us/microsoft-365/word), [Excel](https://www.microsoft.com/en-us/microsoft-365/excel), [PowerPoint](https://www.microsoft.com/en-us/microsoft-365/powerpoint), [Visio](https://www.microsoft.com/en-us/microsoft-365/visio), [OneNote](https://www.microsoft.com/en-us/microsoft-365/onenote), [Access](https://www.microsoft.com/en-us/microsoft-365/access) and [Project](https://www.microsoft.com/en-us/microsoft-365/project) files already carry and keeps them in your catalog: title, author, company, keywords, creation and modification dates, and counts such as pages, words, slides, worksheets, tables and tasks. It also picks up the small preview picture stored inside each document, and for [Word](https://www.microsoft.com/en-us/microsoft-365/word) files a short piece of the body text so you can search by words used inside a document. Files are only read and never altered, converted or opened in Office, and a password-protected document is reported as protected instead of being decrypted.

## Installation

### From the SkyCD marketplace (recommended)

1. Open SkyCD and go to **Options → Plugins**.
2. Search for "Microsoft Office Document Metadata" in the marketplace and choose **Install**.
3. SkyCD activates the plugin; restart is not required.

### Manual installation

1. Download the latest `SkyCD.Plugin.Metadata.Office.<version>.nupkg` from the [releases page](https://github.com/SkyCD/SkyCD.Plugin.Metadata.Office/releases).
2. A `.nupkg` file is a ZIP archive: extract it and copy the contents of `lib/` into a new folder under your SkyCD plugin folder (set under **Options → Plugins → Plugin folder**).
3. In **Options → Plugins**, rescan the plugin folder if SkyCD does not pick the plugin up.

The plugin is also published to the SkyCD marketplace feed and to the SkyCD GitHub Packages NuGet feed, so a private deployment can install it from either.

## Usage

1. Install the plugin as above. It adds no window of its own; it works while SkyCD scans and reads your catalog.
2. Leave **Options → Events → When new item found → Include metadata** checked (it is on by default). This is the switch that asks SkyCD to read details from each file it finds.
3. Add a folder of Office documents to a catalog: open **Add To List**, choose **From Folder**, pick a folder such as `D:\Documents\Reports`, or drop the folder onto the SkyCD window. While scanning, SkyCD reads every supported file: `.docx`, `.doc`, `.docm`, `.dotx`, `.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.pptx`, `.ppt`, `.pptm`, `.ppsx`, `.vsdx`, `.vsd`, `.one`, `.onepkg`, `.accdb`, `.mdb`, `.mpp` and the matching template variants.
4. Select an entry and press **Alt+Enter** (or the **Properties** toolbar button). The **Properties** tab now lists what that document carries, for example `Title: Quarterly Report`, `Author: J. Smith`, `Company: Contoso`, `CreatedAt: 2024-03-11 09:14`, `ModifiedAt: 2024-04-02 16:40`, `PageCount: 18`, `WordCount: 7420`. Fields the document does not carry are left out, so an empty list means "the file never said", not "the value is zero".
5. The preview image the document stores for itself appears as the entry's thumbnail in the catalog browser.
6. Filter by what you collected: **Advanced search → Metadata** matches the stored values, so `Author contains "J. Smith"` returns that author's documents, and `TextExcerpt contains "annual revenue"` finds the [Word](https://www.microsoft.com/en-us/microsoft-365/word) files that use the phrase.

## Supported formats

[Word](https://www.microsoft.com/en-us/microsoft-365/word), [Excel](https://www.microsoft.com/en-us/microsoft-365/excel), [PowerPoint](https://www.microsoft.com/en-us/microsoft-365/powerpoint), [Visio](https://www.microsoft.com/en-us/microsoft-365/visio), [OneNote](https://www.microsoft.com/en-us/microsoft-365/onenote), [Access](https://www.microsoft.com/en-us/microsoft-365/access) and [Project](https://www.microsoft.com/en-us/microsoft-365/project) file formats, including [Office Open XML](https://ecma-international.org/publications-and-standards/standards/ecma-376/).

## License

[MIT](LICENSE). Bundled dependencies retain their own licenses:

- [OpenMcdf](third-party-licenses/OpenMcdf) (MPL-2.0)

## Contributing

- Report bugs and request features through [GitHub Issues](https://github.com/SkyCD/SkyCD.Plugin.Metadata.Office/issues).
- To fix a bug or add a feature, fork the repository and open a pull request against `main`.
- Development setup: the current .NET SDK (see `global.json`). The plugin builds from the published `SkyCD.SDK` package, so no SkyCD checkout is needed. Restore only requires access to the SkyCD GitHub Packages feed configured in `NuGet.Config`.
- Build and test: `dotnet build src/SkyCD.Plugin.Metadata.Office/SkyCD.Plugin.Metadata.Office.csproj -c Release` and `dotnet test tests/SkyCD.Plugin.Metadata.Office.Tests/SkyCD.Plugin.Metadata.Office.Tests.csproj -c Release`.