#region Copyright (C) 2003-2026 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2026 Stimulsoft     							}
{	ALL RIGHTS RESERVED												}
{																	}
{	The entire contents of this file is protected by U.S. and		}
{	International Copyright Laws. Unauthorized reproduction,		}
{	reverse-engineering, and distribution of all or any portion of	}
{	the code contained in this file is strictly prohibited and may	}
{	result in severe civil and criminal penalties and will be		}
{	prosecuted to the maximum extent possible under the law.		}
{																	}
{	RESTRICTIONS													}
{																	}
{	THIS SOURCE CODE AND ALL RESULTING INTERMEDIATE FILES			}
{	ARE CONFIDENTIAL AND PROPRIETARY								}
{	TRADE SECRETS OF Stimulsoft										}
{																	}
{	CONSULT THE END USER LICENSE AGREEMENT FOR INFORMATION ON		}
{	ADDITIONAL RESTRICTIONS.										}
{																	}
{*******************************************************************}
*/
#endregion Copyright (C) 2003-2026 Stimulsoft

using System.Drawing;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using CrystalDecisions.CrystalReports.Engine;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.CrossTab;
using Stimulsoft.Report.Dictionary;
using Ras = CrystalDecisions.ReportAppServer.ReportDefModel;

namespace Import.CrystalReports
{
    public sealed partial class StiCrystalReportsHelper
    {
        #region Fields.CrossTabs
        private StiDataSource crossTabDataSource;
        #endregion

        #region Methods.CrossTabs
        private StiComponent ImportCrossTabObject(ReportObject obj)
        {
            var border = obj.Border;
            var crossTab = new StiCrossTab
            {
                Border = ConvertBorder(border),
                Brush = new StiSolidBrush(GetBackgroundColorFromBorder(obj))
            };
            crossTab.Border.DropShadow = border.HasDropShadow;
            ConvertProperties(crossTab, obj);

            // The RAS cross-tab exposes its style but no field roles. Report groups and summaries
            // belong to the whole report and cannot identify the axes of a particular cross-tab.
            var warning = StiWarning.GetWarningCrossTab(obj.Name);

            var source = dataSourcesOnThisPage.Count == 1 ? mainDataSource : crossTabDataSource;
            if (source != null)
                crossTab.DataSourceName = source.Name;

            else if (dataSourcesOnThisPage.Count > 1)
                warning.Message += " Select the data source manually.";

            try
            {
                if (StiCrystalVersion.Loaded.Major < StiCrystalVersion.CrystalForVS ||
                    !TryApplyCrossTabStyle(crossTab, obj))
                    warning.Message += " The cross-tab style is unavailable.";
            }
            catch (COMException ex)
            {
                warning.Message += $" Cannot read the cross-tab style (0x{ex.ErrorCode:X8}).";
            }

            warningList.Add(warning);
            return crossTab;
        }

        // XI R2 and 2008 have no ISCRCrossTabStyle. Only resolve it with the 13.x RAS assemblies.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private bool TryApplyCrossTabStyle(StiCrossTab crossTab, ReportObject obj)
        {
            var rasObject = GetRasReportObject(obj) as Ras.ISCRCrossTabObject;
            var style = rasObject?.CrossTabFormat?.CrossTabStyle;
            if (style == null)
                return false;

            ApplyCrossTabStyle(crossTab, obj.Name, style);
            return true;
        }

        private void ApplyCrossTabStyle(StiCrossTab crossTab, string objectName, Ras.ISCRCrossTabStyle style)
        {
            var baseName = StiNameValidator.CorrectName(objectName + "Style");
            var name = baseName;

            for (var index = 2; stimulReport.Styles.Contains(name); index++)
            {
                name = baseName + index;
            }

            // Keep the options that cannot be applied without the original fields for manual setup.
            var showGrid = style.EnableShowGrid;
            var description = $"Show grid = {showGrid}, cell margins = {style.EnableShowCellMargins}, " +
                $"suppress empty rows = {style.EnableSuppressEmptyRows}, " +
                $"suppress empty columns = {style.EnableSuppressEmptyColumns}, " +
                $"keep columns together = {style.EnableKeepColumnsTogether}, " +
                $"repeat row labels = {style.EnableRepeatRowLabels}, " +
                $"suppress row grand totals = {style.EnableSuppressRowGrandTotals}, " +
                $"suppress column grand totals = {style.EnableSuppressColumnGrandTotals}.";

            var target = new StiCrossTabStyle(name, description);
            var row = GetCrossTabColor(style.RowGrandTotalColor);
            var column = GetCrossTabColor(style.ColumnGrandTotalColor);
            if (!row.IsEmpty)
            {
                target.TotalCellRowBackColor = row;
                target.TotalCellRowForeColor = GetTotalTextColor(row, target);
            }

            if (!column.IsEmpty)
            {
                target.TotalCellColumnBackColor = column;
                target.TotalCellColumnForeColor = GetTotalTextColor(column, target);
            }

            if (!showGrid)
                target.LineColor = Color.Transparent;

            stimulReport.Styles.Add(target);
            crossTab.CrossTabStyle = target.Name;
        }

        private static Color GetCrossTabColor(uint value)
        {
            if (value == uint.MaxValue)
                return Color.Empty;

            return value == 0xff000000 ? Color.Transparent : ColorTranslator.FromOle(unchecked((int)value));
        }

        private static Color GetTotalTextColor(Color color, StiCrossTabStyle style)
        {
            return color.A == 0 || color.GetBrightness() >= 0.5f ? style.CellForeColor : Color.White;
        }

        private static void AddCrossTabRecordSelection(StiDataBand dataBand, string expression)
        {
            if (dataBand.Page == null || string.IsNullOrEmpty(dataBand.DataSourceName))
                return;

            foreach (var crossTab in dataBand.Page.GetComponents().OfType<StiCrossTab>())
            {
                if (crossTab.DataSourceName != dataBand.DataSourceName)
                    continue;

                crossTab.Filters.Add(new StiFilter(expression));
                crossTab.FilterMode = StiFilterMode.And;
                crossTab.FilterOn = true;
            }
        }
        #endregion
    }
}
