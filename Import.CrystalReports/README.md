# SAP Crystal Reports to Stimulsoft Reports Converter

Convert Crystal Reports templates (`.rpt`) to Stimulsoft Reports templates (`.mrt`). The installed SAP Crystal Reports runtime determines which source files the utility can open.

## Build and run the converter

1. On Windows, install Visual Studio 2019 or later with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**.
2. Install a supported [SAP Crystal Reports SDK for Visual Studio](https://pages.community.sap.com/topics/crystal-reports/visual-studio) and use the matching 64-bit SAP Crystal Reports for Visual Studio runtime (13.x). The runtime is required on each computer that runs the converter.
3. Open [`Import.CrystalReports.sln`](../Import.CrystalReports.sln) and restore the NuGet packages. The project uses `Stimulsoft.Reports.Engine` 2026.2.4, `Stimulsoft.Svg` 2026.2.4, and `Stimulsoft.LibExcel` 2026.2.1.
4. Resolve the Crystal Reports references listed below from the SAP SDK. The project looks for them in `Import.CrystalReports/libs`.
5. In the project build settings, set **Platform target** to **x64** for the configuration you will run. Set `Import.CrystalReports` as the startup project, then build and run it.
6. Select a source `.rpt` and an output `.mrt`, click **Convert**, and review the conversion log. Open the saved file in the WinForms Report Designer through **File → Open** and preview the report.

### Crystal Reports assemblies

- `CrystalDecisions.CrystalReports.Engine.dll`
- `CrystalDecisions.ReportAppServer.CommonObjectModel.dll`
- `CrystalDecisions.ReportAppServer.DataDefModel.dll`
- `CrystalDecisions.ReportAppServer.ReportDefModel.dll`
- `CrystalDecisions.Shared.dll`
- `CrystalDecisions.ReportAppServer.ClientDoc.dll`
- `CrystalDecisions.ReportAppServer.Controllers.dll`

## Convert a folder from C#

Create a **Console App (.NET Framework)** targeting **.NET Framework 4.8** and set its platform target to **x64**. Add a project reference to `Import.CrystalReports.csproj`, add the Crystal Reports SDK references listed above, and install the same version of `Stimulsoft.Reports.Engine` used by the converter. Run the app on a computer with the matching 64-bit SAP runtime.

Save this example as `Program.cs`. Pass the input and output directories as the two arguments, for example `ConvertCrystalReports.exe "C:\Reports\Crystal" "C:\Reports\Stimulsoft"`. The example converts files directly inside the input directory. Existing output files are skipped.

```csharp
using System;
using System.IO;
using Import.CrystalReports;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args.Length != 2 || !Directory.Exists(args[0]))
        {
            Console.Error.WriteLine(
                "Usage: ConvertCrystalReports <existing-input-directory> <output-directory>");
            return 2;
        }

        string outputDirectory = Directory.CreateDirectory(args[1]).FullName;
        bool needsReview = false;

        foreach (string inputPath in Directory.EnumerateFiles(args[0], "*.rpt"))
        {
            string outputPath = Path.Combine(
                outputDirectory, Path.GetFileNameWithoutExtension(inputPath) + ".mrt");

            if (File.Exists(outputPath))
            {
                Console.WriteLine("Skipped existing file: " + outputPath);
                continue;
            }

            try
            {
                var converter = new StiCrystalReportsHelper();
                using (var source = StiCrystalReportsHelper.OpenReport(inputPath))
                using (var report = converter.Convert(source))
                {
                    report.Save(outputPath);
                }

                if (converter.IsPartial)
                {
                    Console.Error.WriteLine("Partial conversion: " + outputPath);
                    needsReview = true;
                }
                else
                {
                    Console.WriteLine("Saved: " + outputPath);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(inputPath + ": " + ex.Message);
                needsReview = true;
            }
        }

        return needsReview ? 1 : 0;
    }
}
```

## Conversion coverage

The converter handles report sections and fields, groups, sorting, filters, Crystal and Basic formulas, totals, parameters, data connections and SQL, subreports, and charts. Some reports convert partially.

- Cross-tabs retain their position and style. Rebuild the cross-tab content in the designer.
- Maps and OLAP grids are skipped. Recreate them where required.
- Enter database credentials again. Database passwords are unavailable in the source template.
- Review conversion warnings and fix any flagged formulas, summaries, or running totals. Compare the rendered report with the original.

## Troubleshooting

If the converter cannot load a report, check that the SAP SDK references resolve, the process runs as x64, and the matching SAP runtime is installed. Use 64-bit database drivers for connections made by the converter. If a batch result is partial, run that report through the standalone utility to see the detailed conversion log.

## Links

- [Migrate from Crystal Reports](https://www.stimulsoft.com/en/solutions/crystal-reports)
- [SAP SDK and runtime downloads](https://pages.community.sap.com/topics/crystal-reports/visual-studio)
- [Stimulsoft Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
