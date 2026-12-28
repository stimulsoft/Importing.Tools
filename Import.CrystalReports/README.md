# SAP Crystal Reports to Stimulsoft Reports Converter

Convert SAP Crystal Reports report templates to Stimulsoft Reports (`.mrt`).

## Input formats

`.rpt`. The installed SAP Crystal Reports runtime determines which files the utility can open.

## Convert and open in the WinForms Report Designer

1. Run the standalone converter using the steps below.
2. Select the input file and output `.mrt` path, then click **Convert**.
3. Open the saved `.mrt` through **File → Open** and preview the report.

## Build and run from source

1. On Windows, install Visual Studio with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**.
2. Install SAP Crystal Reports, developer version for Visual Studio, using a support pack compatible with your Visual Studio version. Resolve the project's `CrystalDecisions.*` references from that SDK. The project looks under `libs` for these assemblies. Use matching SDK assemblies and keep the SDK and runtime versions aligned.
3. On the machine running the utility, use the installed SAP runtime that matches the process architecture. For example, build for `x64` with the 64-bit runtime. For `x86`, verify that the SAP support pack still supplies a 32-bit runtime.
4. Open [`Import.CrystalReports.sln`](../Import.CrystalReports.sln) and restore the solution's NuGet packages. The project references `Stimulsoft.LibExcel 2026.2.1`, `Stimulsoft.Reports.Engine 2026.2.4`, `Stimulsoft.Svg 2026.2.4`.
5. Set `Import.CrystalReports` as the startup project, build, and run it. Select the source and output paths, then click **Convert**.

## C# example

Use this snippet inside the converter project, with the conversion statements in a method. The example uses the project's report loader and the SAP runtime.

```csharp
using Import.CrystalReports;

using (var source = StiCrystalReportsHelper.OpenReport("report.rpt"))
using (var report = new StiCrystalReportsHelper().Convert(source))
{
    report.Save("report.mrt");
}
```

## Conversion coverage

The utility can save a partial report. Review the conversion warnings, especially for formulas, summaries, and running totals. Reconnect data sources as needed and compare the rendered result with the original.

## Troubleshooting

If loading fails, check that the SAP SDK references resolve and that the installed runtime matches the process architecture. If package references fail to resolve, restore NuGet packages from the repository root solution for this converter. Install the runtime through SAP's installer so its native components are registered.

## Links

- [Migrate from Crystal Reports](https://www.stimulsoft.com/en/solutions/crystal-reports)
- [SAP SDK and runtime downloads](https://help.sap.com/docs/support_content/crystalreports/3354091173.html)
- [Stimulsoft Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
