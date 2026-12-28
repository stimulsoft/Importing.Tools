# Report Converters for Stimulsoft Reports

Convert reports from Crystal Reports, SSRS, DevExpress XtraReports, FastReport, Telerik and other tools to the Stimulsoft Reports format (`.mrt`). Most converters are built into the WinForms Report Designer. Crystal Reports and DevExpress XtraReports use standalone conversion utilities. This repository contains the C# source for the converters.

## Choose a converter

| Source | Input formats | How to convert |
| --- | --- | --- |
| [ActiveReports](Import.ActiveReports/README.md) | `.rpx`, `.rdlx`, `.rdlx-json` | WinForms Report Designer |
| [ComponentOne Reports](Import.ComponentOneReports/README.md) | `.xml` | WinForms Report Designer |
| [SAP Crystal Reports](Import.CrystalReports/README.md) | `.rpt` | Standalone utility with the SAP Crystal Reports runtime |
| [FastReport](Import.FastReports/README.md) | `.frx`, `.fr3` | WinForms Report Designer (FastReport layout) |
| [List & Label](Import.ListAndLabel/README.md) | `.srt` | WinForms Report Designer |
| [Microsoft SQL Server Reporting Services (SSRS)](Import.ReportingServices/README.md) | `.rdl`, `.rdlc` | WinForms Report Designer |
| [Report Sharp Shooter](Import.ReportSharpShooter/README.md) | `.rst` | WinForms Report Designer |
| [Rich Text Format (RTF)](Import.RichText/README.md) | `.rtf` | WinForms Report Designer |
| [Telerik Reporting](Import.TelerikReports/README.md) | `.trdx`, `.trdp` | WinForms Report Designer |
| [Visual FoxPro](Import.VisualFoxPro/README.md) | `.frx` | WinForms Report Designer (FoxPro report table, with matching `.frt` when available) |
| [DevExpress XtraReports (legacy)](Import.XtraReports/README.md) | `.repx` | Standalone utility with DevExpress 17.1.6 and Stimulsoft Reports.Net 2017.1.11 |
| [DevExpress XtraReports (XML)](Import.XtraReports2025/README.md) | `.repx` | Standalone XML utility with Stimulsoft Reports.Engine 2026.4.4 |

### Import in the WinForms Report Designer

Choose **File → Open → Import**, select the source product, and open the report. Preview the converted report and save it as `.mrt`. For `.frx` files, choose the converter for the product that created the file.

### Run a standalone converter

Open the linked converter guide for setup and dependencies. For DevExpress layouts saved as XML, start with **Import.XtraReports2025**. Use **Import.XtraReports** for legacy layouts that require the DevExpress 17.1 loader. After conversion, open the saved `.mrt` in the designer.

## Build from source

On Windows, install Visual Studio with the **.NET desktop development** workload and the **.NET Framework 4.8 targeting pack**. Open the converter's solution at the repository root, restore its NuGet packages, set the converter as the startup project, and run it. [Imports.All.sln](Imports.All.sln) contains all projects. See each converter guide for additional dependencies and a C# example.

Review conversion warnings, reconnect data sources as needed, and compare the preview with the original before publishing. Some source components and expressions may require manual changes.

## Resources

- [Report Designer import guide](https://docs.stimulsoft.com/Stimulsoft.Reports.Dashboards.User.Manual/Reports_Designer/File_Menu/Open.html)
- [Migrate from Crystal Reports](https://www.stimulsoft.com/en/solutions/crystal-reports)
- [Live demo](https://demo.stimulsoft.com/#Net)
- [Downloads](https://www.stimulsoft.com/en/downloads)
- [Stimulsoft Forum](https://forum.stimulsoft.com/)
- [License](LICENSE.md)
