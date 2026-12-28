# DevExpress XtraReports to Stimulsoft Reports Converter (Legacy)

Convert DevExpress XtraReports (legacy) report templates to Stimulsoft Reports (`.mrt`).

## Input formats

`.repx`. The project uses the DevExpress 17.1.6 layout loader.

## Convert and open in the WinForms Report Designer

1. Run the standalone converter using the steps below.
2. Select the input file and output `.mrt` path, then click **Convert**.
3. Open the saved `.mrt` through **File → Open** and preview the report.

## Build and run from source

1. On Windows, install Visual Studio with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**.
2. Resolve `DevExpress.Data.v17.1`, `DevExpress.Printing.v17.1.Core`, and `DevExpress.XtraReports.v17.1` from your licensed DevExpress 17.1.6 installation. These assemblies are supplied separately.
3. Open [`Import.XtraReports.sln`](../Import.XtraReports.sln) and restore the solution's NuGet packages. The project references `Stimulsoft.Reports.Net 2017.1.11`.
4. Set `Import.XtraReports` as the startup project, build, and run it. Select the source and output paths, then click **Convert**.

## C# example

Use this snippet inside the converter project, with the conversion statements in a method.

```csharp
using Import.XtraReports;

using (var report = new StiXtraReportsHelper().Convert("report.repx"))
{
    report.Save("report.mrt");
}
```

## Conversion coverage

The converter loads layouts through DevExpress 17.1.6. Check the converted expressions, data connections, and layout before publishing.

## Troubleshooting

If the report was saved by a newer DevExpress designer, try the [XML converter](../Import.XtraReports2025/README.md). If package references fail to resolve, restore NuGet packages from the repository root solution for this converter.

## Links

- [Stimulsoft Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
