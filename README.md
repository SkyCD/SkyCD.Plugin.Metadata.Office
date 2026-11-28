# Microsoft Office Document Metadata for SkyCD

Read titles, authors, dates, and statistics from Microsoft Office files while indexing.

## Install and use

In SkyCD 3, open **Options → Plugins → Browse**, search for **Microsoft Office Document Metadata**, and install it. Restart SkyCD to load the plugin.

## Supported formats

[Word, Excel, PowerPoint, Visio, OneNote, Access, and Project file formats](https://learn.microsoft.com/en-us/openspecs/office_file_formats/), including [Office Open XML](https://ecma-international.org/publications-and-standards/standards/ecma-376/).

## Run the tests

Run the test suite with the .NET 10 SDK and read access to the SkyCD GitHub Packages NuGet source.

    dotnet test tests/SkyCD.Plugin.Metadata.Office.Tests/SkyCD.Plugin.Metadata.Office.Tests.csproj -c Release

## License

[MIT](LICENSE). The [original SkyCD notice](NOTICE-SkyCD-BSD-2-Clause.txt) accompanies the extracted code.
