# Rich Text Format (RTF) to Stimulsoft Reports Converter

Convert Rich Text Format (RTF) report content to Stimulsoft Reports (`.mrt`).

## Input formats

`.rtf`. Use a report saved in one of these formats.

## Convert and open in the WinForms Report Designer

1. In the WinForms Report Designer, go to **File → Open → Import**.
2. Select the source format and open the input file.
3. Preview the imported report and save it as an `.mrt` template.

## Build and run from source

1. On Windows, install Visual Studio with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**.
2. Open [`Import.RichText.sln`](../Import.RichText.sln) and restore the solution's NuGet packages. The project references `Stimulsoft.Reports.Engine 2026.4.3`, `Stimulsoft.Svg 2026.4.3`.
3. Set `Import.RichText` as the startup project, build, and run it. Select the source and output paths, then click **Convert**.

## C# example

Use this snippet inside the converter project, with the conversion statements in a method.

```csharp
using System.IO;
using Stimulsoft.Report.Import;

var result = StiRtfHelper.Import(File.ReadAllBytes("report.rtf"));
using (var report = result.Report)
{
    report.Save("report.mrt");
}
```

## Conversion coverage

Compare text formatting and page layout after conversion.

## Troubleshooting

Confirm the input is a valid RTF document. If package references fail to resolve, restore NuGet packages from the repository root solution for this converter.

## Links

- [Stimulsoft Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
