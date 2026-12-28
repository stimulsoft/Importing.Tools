# DevExpress XtraReports to Stimulsoft Reports Converter (XML)

Convert DevExpress XtraReports (XML) report templates to Stimulsoft Reports (`.mrt`).

## Input formats

`.repx`. Use a REPX layout saved with XML serialization. A complete source-version compatibility list is unavailable.

## Convert and open in the WinForms Report Designer

1. Run the standalone converter using the steps below.
2. Select the input file and output `.mrt` path, then click **Convert**.
3. Open the saved `.mrt` through **File → Open** and preview the report.

## Build and run from source

1. On Windows, install Visual Studio with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**.
2. Open [`Import.XtraReports2025.sln`](../Import.XtraReports2025.sln) and restore the solution's NuGet packages. The project references `Stimulsoft.Reports.Engine 2026.4.4`, `Stimulsoft.Svg 2026.4.4`. The project reads REPX XML directly and builds with these NuGet dependencies.
3. Set `Import.XtraReports2025` as the startup project, build, and run it. Select the source and output paths, then click **Convert**.

## C# example

Use this snippet inside the converter project, with the conversion statements in a method.

```csharp
using System.IO;
using Stimulsoft.Report.Import;

var result = StiDevExpressHelper.Import(File.ReadAllBytes("report.repx"));
using (var report = result.Report)
{
    report.Save("report.mrt");
}
```

## Conversion coverage

The converter reads XML layouts. Some DevExpress functions and barcode types need manual adjustment.

## Troubleshooting

If the file cannot be parsed, check that it was saved as XML. For a legacy layout that requires the DevExpress runtime, see the [legacy converter](../Import.XtraReports/README.md). If package references fail to resolve, restore NuGet packages from the repository root solution for this converter.

## Links

- [Stimulsoft Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
