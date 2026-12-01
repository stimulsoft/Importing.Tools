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

using System;
using System.IO;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.Linq;
using System.Net.Mime;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using Stimulsoft.Report.Components.TextFormats;
using Stimulsoft.Base;

namespace Stimulsoft.Report.Import
{
    public class StiActiveReportsHelper
    {
        #region Consts
        private const string DataSourceName = "ds";

        // The name of the band of the details is known when all the sections are read.
        private const string DataBandPlaceholder = "<%DataBand%>";

        private const string XmlDatabaseName = "XmlConnection";

        private const string NormalStyleName = "Normal";
        #endregion

        #region Fields
        List<string> errorList = null;
        private List<string> fields = new List<string>();
        private Dictionary<string, string> fieldNames = new Dictionary<string, string>();
        private HashSet<string> columnNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private Dictionary<string, string> calcFields = new Dictionary<string, string>();
        private Dictionary<string, Type> columnTypes = new Dictionary<string, Type>();
        private List<StiDataBand> dataBands = new List<StiDataBand>();
        private List<StiText> summaryTexts = new List<StiText>();
        private string dataFolder;
        private List<string> xmlTablePath;
        private Dictionary<string, StiDataSource> xmlSources = new Dictionary<string, StiDataSource>();
        private Dictionary<string, Dictionary<string, string>> styleSheet =
            new Dictionary<string, Dictionary<string, string>>();
        private Dictionary<string, string> styleParents = new Dictionary<string, string>();
        private static readonly Regex sqlParameterRegex =
            new Regex(@"(?<quote>['""]?)<%(?<body>.*?)%>\k<quote>", RegexOptions.Compiled | RegexOptions.Singleline);
        #endregion

        #region Root node
        public void ProcessRootNode(XmlNode rootNode, StiReport report, List<string> errorList)
        {
            this.errorList = errorList;
            this.fields.Clear();
            this.fieldNames.Clear();
            this.columnNames.Clear();
            this.calcFields.Clear();
            this.columnTypes.Clear();
            this.dataBands.Clear();
            this.summaryTexts.Clear();
            this.xmlTablePath = null;
            this.xmlSources.Clear();
            this.styleSheet.Clear();
            this.styleParents.Clear();
            report.ReportUnit = StiReportUnitType.HundredthsOfInch;

            // The fields have no types in the layout and the expressions of the fields are written in the code
            // of ActiveReports: the interpretation evaluates them with the values of the data as they are.
            report.CalculationMode = StiCalculationMode.Interpretation;
            StiPage page = report.Pages[0];

            if (rootNode.Attributes["DocumentName"] != null)
            {
                report.ReportName = rootNode.Attributes["DocumentName"].Value;
            }
            if (rootNode.Attributes["Version"] != null)
            {
                report.ReportDescription = "ActiveReports Version: " + rootNode.Attributes["Version"].Value;
            }

            //ScriptLang="C#"
            //MasterReport="0"

            bool pageSettingsUsed = false;
            StiDataSource dataSource = null;

            foreach (XmlNode node in rootNode.ChildNodes)
            {
                switch (node.Name)
                {

                    case "Sections":
                        ProcessSections(node, report, page);
                        break;

                    case "DataSources":
                        dataSource = ProcessDataSources(node, report);
                        break;

                    case "CalculatedFields":
                        ProcessCalculatedFields(node);
                        break;

                    case "ReportComponentTray":
                        ProcessReportComponentTray(node, report);
                        break;
                    case "PageSettings":
                        pageSettingsUsed = ProcessPageSettings(node, report, page);
                        break;
                    case "Parameters":
                        ProcessParameters(node, report);
                        break;

                    case "StyleSheet":
                        ProcessStyleSheet(node, report);
                        break;

                    //case "EmbeddedImages":
                    //    ProcessEmbeddedImagesType(node);
                    //    break;

                    //case "wwwwWidth":
                    //    //ignored or not implemented yet
                    //    break;

                    default:
                        ThrowError(rootNode.Name, node.Name);
                        break;
                }
            }

            #region Check PageSetting
            double printWidth = ToHi(rootNode.Attributes["PrintWidth"].Value);
            if (!pageSettingsUsed)
            {
                double marginLR = (page.PageWidth - printWidth) / 2;
                if (marginLR < 0) marginLR = 0;
                page.Margins.Left = marginLR;
                page.Margins.Right = marginLR;
            }
            if (page.Margins.Left + page.Margins.Right + printWidth > page.PageWidth * 1.1)
            {
                page.PaperSize = System.Drawing.Printing.PaperKind.Custom;
                page.PageWidth = page.Margins.Left + page.Margins.Right + printWidth;
            }
            #endregion

            #region Check DataSource
            // The data of a report without a data source is given by the code of the application.
            if (dataSource == null && (fields.Count > 0 || calcFields.Count > 0))
            {
                dataSource = new StiDataTableSource(string.Empty, DataSourceName, DataSourceName);
                report.Dictionary.DataSources.Add(dataSource);
            }

            if (dataSource != null)
            {
                AddColumns(dataSource, report);

                foreach (var dataBand in dataBands)
                {
                    dataBand.DataSourceName = DataSourceName;
                }
            }

            var dataBandName = dataBands.Count > 0 ? dataBands[0].Name : null;

            foreach (var summaryText in summaryTexts)
            {
                summaryText.Text = dataBandName != null
                    ? summaryText.Text.Value.Replace(DataBandPlaceholder, dataBandName)
                    : summaryText.Text.Value.Replace(DataBandPlaceholder + ", ", string.Empty)
                        .Replace(DataBandPlaceholder, string.Empty);
            }
            #endregion

        }
        #endregion

        #region Sections
        private void ProcessSections(XmlNode baseNode, StiReport report, StiPage page)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "Section":
                        ProcessSection(node, report, page);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
        }

        private void ProcessSection(XmlNode baseNode, StiReport report, StiPage page)
        {
            string sectionType = baseNode.Attributes["Type"].Value;
            StiBand band = new StiDataBand();
            if (sectionType == "ReportHeader") band = new StiReportTitleBand();
            if (sectionType == "PageHeader") band = new StiPageHeaderBand();
            if (sectionType == "GroupHeader") band = new StiGroupHeaderBand();
            if (sectionType == "Detail") band = new StiDataBand();
            if (sectionType == "GroupFooter") band = new StiGroupFooterBand();
            if (sectionType == "PageFooter") band = new StiPageFooterBand();
            if (sectionType == "ReportFooter") band = new StiReportSummaryBand();

            if (band is StiDataBand)
                dataBands.Add((StiDataBand)band);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        band.Name = node.Value;
                        break;
                    case "Height":
                        band.Height = ToHi(node.Value);
                        break;
                    case "BackColor":
                        band.Brush = new StiSolidBrush(ParseColor(node));
                        break;

                    case "CanGrow":
                        if (node.Value == "0") band.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "1") band.CanShrink = true;
                        break;

                    case "Type":
                        //ignored or not implemented yet
                        break;

                    case "DataField":
                        if (band is StiGroupHeaderBand) (band as StiGroupHeaderBand).Condition = new StiGroupConditionExpression("{" + ConvertExpression(node.Value, report) + "}");
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "Control":
                        ProcessControl(node, report, page, band);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }

            page.Components.Add(band);
        }
        #endregion

        #region Controls
        private void ProcessControl(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            string sectionType = baseNode.Attributes["Type"].Value;
            StiComponent component = null;

            switch (sectionType)
            {
                case "AR.Field":
                    component = ProcessARField(baseNode, report, page, band);
                    break;
                case "AR.Label":
                    component = ProcessARLabel(baseNode, report, page, band);
                    break;
                case "AR.Line":
                    component = ProcessARLine(baseNode, report, page, band);
                    break;
                case "AR.Subreport":
                    component = ProcessARSubreport(baseNode, report, page, band);
                    break;
                case "AR.CheckBox":
                    component = ProcessARCheckBox(baseNode, report, page, band);
                    break;
                case "AR.RTF":
                    component = ProcessARRTF(baseNode, report, page, band);
                    break;
                case "AR.Image":
                    component = ProcessARImage(baseNode, report, page, band);
                    break;

                //case "Type":
                //    //ignored or not implemented yet
                //    break;

                default:
                    ThrowError(baseNode.Name, sectionType);
                    break;
            }

            if (component is StiText || component is StiCheckBox)
                ApplyStyle(baseNode, component);

            if (component != null)
            {
                //comp.Name = CheckComponentsNames(obj.Name);

                if ((component is StiVerticalLinePrimitive) || (component is StiRectanglePrimitive))
                {
                    StiStartPointPrimitive start = new StiStartPointPrimitive();
                    start.Name = StiNameCreation.CreateName(report, "StartPoint");
                    start.Left = component.Left;
                    start.Top = component.Top;
                    start.ReferenceToGuid = component.Guid;
                    start.Parent = band;
                    start.Page = page;
                    band.Components.Add(start);

                    StiEndPointPrimitive end = new StiEndPointPrimitive();
                    end.Name = StiNameCreation.CreateName(report, "EndPoint");
                    end.Left = component.Right;
                    end.Top = component.Bottom;
                    end.ReferenceToGuid = component.Guid;
                    end.Parent = band;
                    end.Page = page;
                    band.Components.Add(end);

                    component.Top += band.Top;
                    page.Components.Add(component);
                }
                else
                {
                    band.Components.Add(component);
                }

                component.Page = page;
                component.Report = report;
            }
        }

        private bool ProcessCommonControlProperties(XmlNode node, StiComponent component)
        {
            IStiBorder border = component as IStiBorder;

            switch (node.Name)
            {
                case "Name":
                    component.Name = node.Value;
                    return true;
                case "Left":
                    component.Left = ToHi(node.Value);
                    return true;
                case "Top":
                    component.Top = ToHi(node.Value);
                    return true;
                case "Width":
                    component.Width = ToHi(node.Value);
                    return true;
                case "Height":
                    component.Height = ToHi(node.Value);
                    return true;
                case "Visible":
                    if (node.Value == "0") component.Enabled = false;
                    return true;


                case "BorderLeftStyle":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).LeftSide.Style = ParseLineStyle(node.Value);
                    }
                    return true;
                case "BorderLeftColor":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).LeftSide.Color = ParseColor(node);
                    }
                    return true;

                case "BorderRightStyle":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).RightSide.Style = ParseLineStyle(node.Value);
                    }
                    return true;
                case "BorderRightColor":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).RightSide.Color = ParseColor(node);
                    }
                    return true;

                case "BorderTopStyle":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).TopSide.Style = ParseLineStyle(node.Value);
                    }
                    return true;
                case "BorderTopColor":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).TopSide.Color = ParseColor(node);
                    }
                    return true;

                case "BorderBottomStyle":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).BottomSide.Style = ParseLineStyle(node.Value);
                    }
                    return true;
                case "BorderBottomColor":
                    if (border != null)
                    {
                        if (!(border.Border is StiAdvancedBorder)) border.Border = new StiAdvancedBorder();
                        (border.Border as StiAdvancedBorder).BottomSide.Color = ParseColor(node);
                    }
                    return true;

                case "ClassName":
                    // The class is applied with the style of the control, see ApplyStyle.
                    return true;

                case "PaddingLeft":
                case "PaddingRight":
                case "PaddingTop":
                case "PaddingBottom":
                    if (component is StiText)
                        SetPadding((StiText)component, node.Name, ParseDouble(node.Value));
                    return true;

                case "Angle":
                    // The angle is written in tenths of a degree.
                    if (component is StiText)
                        ((StiText)component).Angle = (float)(ParseDouble(node.Value) / 10);
                    return true;

                case "Type":
                    //ignored
                    return true;

            }
            return false;
        }

        #region AR.Field
        private StiComponent ProcessARField(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiText component = new StiText();
            component.CanGrow = true;
            component.CanShrink = false;
            component.WordWrap = true;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "DataField":
                        component.Text = "{" + ConvertExpression(node.Value, report) + "}";
                        break;
                    case "Text":
                        if (baseNode.Attributes["DataField"] == null)
                        {
                            component.Text = node.Value;
                        }
                        break;

                    case "CanGrow":
                        if (node.Value == "0") component.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "1") component.CanShrink = true;
                        break;

                    case "Style":
                        // The style is applied with the class of the control, see ApplyStyle.
                        break;

                    case "OutputFormat":
                        component.TextFormat = new StiCustomFormatService(node.Value);
                        break;

                    case "SummaryType":
                    case "SummaryFunc":
                    case "SummaryRunning":
                    case "SummaryGroup":
                    case "SummaryDistinct":
                    case "CountNullValues":
                        break;

                    //case "Type":
                    //ignored or not implemented yet
                    //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            ProcessSummary(baseNode, component, band, report);

            return component;
        }

        /// <summary>
        /// A summary of a field: the function, its scope by the section (a footer sums its group, the report
        /// or the page) and the running summary of a section above the footers.
        /// </summary>
        private void ProcessSummary(XmlNode baseNode, StiText component, StiBand band, StiReport report)
        {
            var summaryType = baseNode.Attributes["SummaryType"]?.Value;
            if (string.IsNullOrEmpty(summaryType) || summaryType == "0")
                return;

            if (summaryType == "4")
            {
                component.Text = "{TotalPageCount}";
                return;
            }

            var isDistinct = false;
            var function = GetSummaryFunction(baseNode.Attributes["SummaryFunc"]?.Value, ref isDistinct);
            var dataField = baseNode.Attributes["DataField"]?.Value;

            var running = baseNode.Attributes["SummaryRunning"]?.Value;
            var isFooter = band is StiGroupFooterBand || band is StiReportSummaryBand || band is StiPageFooterBand;
            var isRunning = !isFooter && !string.IsNullOrEmpty(running) && running != "0";

            if (isRunning)
                function += "Running";

            string argument = null;
            if (!string.IsNullOrEmpty(dataField) && (function != "Count" || isDistinct))
                argument = ConvertExpression(dataField, report);

            if (isDistinct && function == "Count")
                function = "CountDistinct";

            if (argument == null && function != "Count")
                return;

            component.Text = argument == null
                ? "{" + function + "(" + DataBandPlaceholder + ")}"
                : "{" + function + "(" + DataBandPlaceholder + ", " + argument + ")}";

            summaryTexts.Add(component);
        }

        /// <summary>
        /// The function of a summary by its number in ActiveReports: Sum, Avg, Count, Min, Max, the variances
        /// and the deviations, then the same functions over the distinct values.
        /// </summary>
        private string GetSummaryFunction(string summaryFunc, ref bool isDistinct)
        {
            int number;
            if (!int.TryParse(summaryFunc, out number))
                number = 0;

            isDistinct = number >= 9;
            if (isDistinct)
                number -= 9;

            switch (number)
            {
                case 0:
                    return isDistinct ? "SumDistinct" : "Sum";

                case 1:
                    return "Avg";

                case 2:
                    return "Count";

                case 3:
                    return "Min";

                case 4:
                    return "Max";

                default:
                    ThrowError(null, null, $"The summary function {summaryFunc} (a variance or a deviation) " +
                        "is not supported, the sum is used instead.");
                    return "Sum";
            }
        }
        #endregion

        #region AR.Label
        private StiComponent ProcessARLabel(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiText component = new StiText();
            component.CanGrow = true;
            component.CanShrink = false;
            component.WordWrap = true;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Caption":
                        component.Text = node.Value;
                        break;

                    case "CanGrow":
                        if (node.Value == "0") component.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "1") component.CanShrink = true;
                        break;

                    case "Style":
                        // The style is applied with the class of the control, see ApplyStyle.
                        break;

                    case "HyperLink":
                        if (node.Value.Length > 0) component.Hyperlink.Value = node.Value;
                        break;

                    //case "Type":
                    //ignored or not implemented yet
                    //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }
        #endregion

        #region AR.Line
        private StiComponent ProcessARLine(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            double x1 = 0;
            double x2 = 0;
            double y1 = 0;
            double y2 = 0;
            string name = null;
            bool enabled = true;
            Color lineColor = Color.Black;
            StiPenStyle lineStyle = StiPenStyle.Solid;
            float lineWeight = 1;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        name = node.Value;
                        break;
                    case "X1":
                        x1 = ToHi(node.Value);
                        break;
                    case "X2":
                        x2 = ToHi(node.Value);
                        break;
                    case "Y1":
                        y1 = ToHi(node.Value);
                        break;
                    case "Y2":
                        y2 = ToHi(node.Value);
                        break;

                    case "LineColor":
                        lineColor = ParseColor(node);
                        break;
                    case "LineStyle":
                        lineStyle = ParseLineStyle(node.Value);
                        break;
                    case "LineWeight":
                        lineWeight = (float)ParseDouble(node.Value);
                        break;

                    case "Visible":
                        if (node.Value == "0") enabled = false;
                        break;

                    case "Type":
                        //ignored or not implemented yet
                        break;

                    default:
                        ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            StiShape shape = new StiShape();
            shape.Left = Math.Min(x1, x2);
            shape.Width = Math.Abs(x2 - x1);
            shape.Top = Math.Min(y1, y2);
            shape.Height = Math.Abs(y2 - y1);
            if ((x1 < x2) && (y1 < y2) || (x1 > x2) && (y1 > y2))
            {
                shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiDiagonalDownLineShapeType();
            }
            else
            {
                shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiDiagonalUpLineShapeType();
            }

            if (shape.Width == 0 || shape.Height == 0)
            {
                StiLinePrimitive line = null;
                if (shape.Width == 0)
                {
                    line = new StiVerticalLinePrimitive();
                    line.Height = shape.Height;
                }
                else
                {
                    line = new StiHorizontalLinePrimitive();
                    line.Width = shape.Width;
                }
                line.Size = lineWeight;
                line.Style = lineStyle;
                line.Color = lineColor;
                line.Left = shape.Left;
                line.Top = shape.Top;
                line.Enabled = enabled;
                line.Name = name;

                return line;
            }
            else
            {
                shape.Style = lineStyle;
                shape.BorderColor = lineColor;
                shape.Size = lineWeight;
                shape.Enabled = enabled;
                shape.Name = name;

                return shape;
            }
        }
        #endregion

        #region AR.Subreport
        private StiComponent ProcessARSubreport(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiSubReport component = new StiSubReport();
            component.CanGrow = true;
            component.CanShrink = true;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "CanGrow":
                        if (node.Value == "0") component.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "0") component.CanShrink = false;
                        break;

                    case "ReportName":
                        component.SubReportPage = report.Pages[node.Value];
                        break;

                    //case "Type":
                    //ignored or not implemented yet
                    //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }
        #endregion

        #region AR.CheckBox
        private StiComponent ProcessARCheckBox(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiCheckBox component = new StiCheckBox();
            component.Checked = new StiCheckedExpression("{true}");

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "DataField":
                        component.Checked = new StiCheckedExpression("{" + ConvertExpression(node.Value, report) + "}");
                        break;

                    case "Style":
                        // The style is applied with the class of the control, see ApplyStyle.
                        break;

                    case "Value":
                        if (baseNode.Attributes["DataField"] == null)
                        {
                            string stValue = node.Value == "1" ? "{true}" : "{false}";
                            component.Checked = new StiCheckedExpression(stValue);
                        }
                        break;

                    case "Caption":
                        //not implemented yet
                        break;

                    //case "Type":
                    //  //ignored or not implemented yet
                    //  //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }
        #endregion

        #region AR.RTF
        private StiComponent ProcessARRTF(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiRichText component = new StiRichText();
            component.CanGrow = true;
            component.CanShrink = false;
            component.WordWrap = true;
            component.RtfText = @"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fnil\fcharset0 Microsoft Sans Serif;}}\viewkind4\uc1\pard\f0\fs17\par}";

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "DataField":
                        component.RtfText = @"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fnil\fcharset0 Microsoft Sans Serif;}{\f1\fnil\fcharset0 Microsoft Sans Serif;}}\viewkind4\uc1\pard\f0\fs17\lang1033\{" + ConvertExpression(node.Value, report) + @"\}\f1\par}";
                        break;

                    case "CanGrow":
                        if (node.Value == "0") component.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "1") component.CanShrink = true;
                        break;

                    case "BackColor":
                        component.BackColor = ParseColor(node);
                        break;

                    //case "Type":
                    //ignored or not implemented yet
                    //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }
        #endregion

        #region AR.Image
        private StiComponent ProcessARImage(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            StiImage component = new StiImage();
            component.CanGrow = false;
            component.CanShrink = false;
            component.Border = new StiBorder(StiBorderSides.None, Color.Transparent, 0, StiPenStyle.None);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "DataField":
                        component.DataColumn = "{" + ConvertExpression(node.Value, report) + "}";
                        break;

                    case "BackColor":
                        component.Brush = new StiSolidBrush(ParseColor(node));
                        break;

                    case "SizeMode":
                        if (node.Value == "1")
                        {
                            component.Stretch = true;
                            component.AspectRatio = false;
                        }
                        else if (node.Value == "2")
                        {
                            component.Stretch = true;
                            component.AspectRatio = true;
                        }
                        else
                        {
                            component.Stretch = false;
                            component.AspectRatio = true;
                        }
                        break;

                    case "PictureAlignment":
                        if (node.Value == "0")
                        {
                            component.HorAlignment = StiHorAlignment.Left;
                            component.VertAlignment = StiVertAlignment.Top;
                        }
                        else if (node.Value == "1")
                        {
                            component.HorAlignment = StiHorAlignment.Right;
                            component.VertAlignment = StiVertAlignment.Top;
                        }
                        else if (node.Value == "3")
                        {
                            component.HorAlignment = StiHorAlignment.Left;
                            component.VertAlignment = StiVertAlignment.Bottom;
                        }
                        else if (node.Value == "4")
                        {
                            component.HorAlignment = StiHorAlignment.Right;
                            component.VertAlignment = StiVertAlignment.Bottom;
                        }
                        else
                        {
                            component.HorAlignment = StiHorAlignment.Center;
                            component.VertAlignment = StiVertAlignment.Center;
                        }
                        break;

                    case "LineColor":
                        component.Border.Color = ParseColor(node);
                        component.Border.Side = StiBorderSides.All;
                        break;
                    case "LineStyle":
                        component.Border.Style = ParseLineStyle(node.Value);
                        component.Border.Side = StiBorderSides.All;
                        break;
                    case "LineWeight":
                        component.Border.Size = (float)ParseDouble(node.Value);
                        component.Border.Side = StiBorderSides.All;
                        break;

                    //case "Type":
                    //  //ignored
                    //  //break;

                    default:
                        if (!ProcessCommonControlProperties(node, component)) ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            if (baseNode.HasChildNodes)
            {
                string st = "";
                int newPos2 = 0;
                if (baseNode.FirstChild.NodeType == XmlNodeType.Text)
                {
                    st = Convert.ToString(baseNode.FirstChild.Value);
                    newPos2 = 9 * 2;
                }
                else if (baseNode.FirstChild.NodeType == XmlNodeType.Element && baseNode.FirstChild.Name.Equals("Data"))
                    st = Regex.Replace(baseNode.FirstChild.InnerText, "[^0-9A-Fa-f]", "");
                
                #region read image data
                MemoryStream tmp = new MemoryStream();
                while (newPos2 < st.Length - 1)
                {
                    
                    tmp.WriteByte((byte)ParseHexTwoCharToInt(st[newPos2], st[newPos2 + 1]));
                    newPos2 += 2;
                }
                byte[] raw = tmp.ToArray();
                byte[] imageBytes = Array.Empty<byte>();
                if (TryFindBmpOffset(raw, out int bmpOffset, out int bmpLength))
                {
                    try
                    {
                        var ms = new MemoryStream(raw, bmpOffset, bmpLength, writable: false);
                        var bmp = new Bitmap(ms);
                        
                        if (bmp.RawFormat.Equals(ImageFormat.Bmp))
                        {
                            var ms2 = new MemoryStream();
                            bmp.Save(ms2, ImageFormat.Png);
                            imageBytes = ms2.ToArray();
                        }
                        else
                            imageBytes = ms.ToArray();
                    }
                    catch (Exception)
                    {
                        imageBytes = raw;
                    }
                }
                else
                {
                    imageBytes = raw;
                }

                #endregion

                component.ImageBytes = imageBytes;
            }

            return component;
        }
        private static bool TryFindBmpOffset(byte[] data, out int offset, out int length)
        {
            offset = -1;
            length = 0;

            for (int i = 0; i <= data.Length - 54; i++)
            {
                if (data[i] != 0x42 || data[i + 1] != 0x4D) continue;

                uint biSize = BitConverter.ToUInt32(data, i + 14);
                bool validDibSize = biSize == 12 || biSize == 16 || biSize == 40 || biSize == 52 || biSize == 56 || biSize == 64 || biSize == 108 || biSize == 124;
                if (!validDibSize) continue;

                uint bfSize = BitConverter.ToUInt32(data, i + 2);
                offset = i;
                length = (bfSize > 0 && i + bfSize <= data.Length)
                    ? (int)bfSize
                    : data.Length - i;
                return true;
            }
            return false;
        }
        #endregion

        #endregion

        #region DataSources
        private StiDataSource ProcessDataSources(XmlNode baseNode, StiReport report)
        {
            StiDataSource dataSource = null;
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "OleDbDataSource":
                        dataSource = ProcessOleDbDataSource(node, report);
                        break;

                    case "SqlDbDataSource":
                        dataSource = ProcessSqlDbDataSource(node, report);
                        break;

                    case "DbDataSource":
                        dataSource = ProcessDbDataSource(node, report);
                        break;

                    case "XmlDataSource":
                        dataSource = ProcessXmlDataSource(node, report);
                        break;

                    case "CsvDataSource":
                        dataSource = ProcessCsvDataSource(node, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
            return dataSource;
        }

        private StiDataSource ProcessOleDbDataSource(XmlNode baseNode, StiReport report)
        {
            var dataBase = new StiOleDbDatabase("OleDbConnection", string.Empty);
            var dataSource = new StiOleDbSource("OleDbConnection", DataSourceName, DataSourceName);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Connect":
                        dataBase.ConnectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        WarnEncryptedConnection(baseNode, node);
                        break;

                    case "SQL":
                        dataSource.SqlCommand = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        private StiDataSource ProcessSqlDbDataSource(XmlNode baseNode, StiReport report)
        {
            var dataBase = new StiSqlDatabase("SqlDbConnection", string.Empty);
            var dataSource = new StiSqlSource("SqlDbConnection", DataSourceName, DataSourceName);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Connect":
                        dataBase.ConnectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        WarnEncryptedConnection(baseNode, node);
                        break;

                    case "SQL":
                        dataSource.SqlCommand = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// A data source of a managed provider of ADO.NET, its name is the name of the provider.
        /// ActiveReports writes only the provider of SQLite so.
        /// </summary>
        private StiDataSource ProcessDbDataSource(XmlNode baseNode, StiReport report)
        {
            var provider = baseNode.Attributes["Name"]?.Value ?? string.Empty;
            var connectionString = string.Empty;
            var sql = string.Empty;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        break;

                    case "Connect":
                        connectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        WarnEncryptedConnection(baseNode, node);
                        break;

                    case "SQL":
                        sql = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            if (!provider.Equals("SQLite", StringComparison.OrdinalIgnoreCase))
            {
                ThrowError(null, null, $"The data provider '{provider}' is not supported, " +
                    "the data source is imported without a connection.");

                var tableSource = new StiDataTableSource(string.Empty, DataSourceName, DataSourceName);
                report.Dictionary.DataSources.Add(tableSource);
                return tableSource;
            }

            var dataBase = new StiSQLiteDatabase("SQLiteConnection", connectionString);
            var dataSource = new StiSQLiteSource("SQLiteConnection", DataSourceName, DataSourceName, sql);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// An XML file and the XPath of its rows. The database of Stimulsoft makes a table of every path of
        /// the elements: CUSTOMERS_CUSTOMER_ORDER, the columns are the attributes (@id) and the child elements,
        /// a child table is joined to its parent by the column relationId.
        /// </summary>
        private StiDataSource ProcessXmlDataSource(XmlNode baseNode, StiReport report)
        {
            var path = baseNode.Attributes["FileURL"]?.Value ?? string.Empty;
            var pattern = baseNode.Attributes["Pattern"]?.Value ?? string.Empty;

            foreach (XmlNode node in baseNode.Attributes)
            {
                if (node.Name != "FileURL" && node.Name != "Pattern")
                    ThrowError(baseNode.Name, "#" + node.Name);
            }

            var dataBase = new StiXmlDatabase(XmlDatabaseName, path);
            dataBase.CastToColumnType = StiColumnTypeProcessing.CastToColumnType;

            xmlTablePath = GetXmlTablePath(path, pattern);

            var dataSource = new StiDataTableSource(XmlDatabaseName + "." + GetXmlTableName(xmlTablePath),
                DataSourceName, DataSourceName);

            xmlSources[GetXmlTableName(xmlTablePath)] = dataSource;

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// A CSV file, the connection string lists the path, the separator and the columns with their types:
        /// Path=Data\Orders.csv;Locale=en-US;ColumnsSeparator=,;HasHeaders=True;Columns=Name,Price(Float).
        /// </summary>
        private StiDataSource ProcessCsvDataSource(XmlNode baseNode, StiReport report)
        {
            var options = ParseCsvConnectionString(baseNode.Attributes["ConnectionString"]?.Value);

            string path;
            options.TryGetValue("Path", out path);
            path = path ?? string.Empty;

            string separator;
            options.TryGetValue("ColumnsSeparator", out separator);
            if (separator == "\\t")
                separator = "\t";

            string hasHeaders;
            if (options.TryGetValue("HasHeaders", out hasHeaders) &&
                hasHeaders.Equals("False", StringComparison.OrdinalIgnoreCase))
            {
                ThrowError(null, null, "A CSV file without the row of the headers is not supported: " +
                    "the first row of the file is read as the names of the columns.");
            }

            string columns;
            if (options.TryGetValue("Columns", out columns))
                ParseCsvColumns(columns);

            if (string.IsNullOrEmpty(separator))
                separator = null;

            var dataBase = new StiCsvDatabase("CsvConnection", path, 0, separator);
            dataBase.CastToColumnType = StiColumnTypeProcessing.CastToColumnType;

            var table = Path.GetFileNameWithoutExtension(path.Replace('\\', '/'));
            var dataSource = new StiDataTableSource("CsvConnection." + table, DataSourceName, DataSourceName);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// Splits the connection string of a CSV file into its options. The separator of the columns can be
        /// the semicolon, the separator of the options as well.
        /// </summary>
        private static Dictionary<string, string> ParseCsvConnectionString(string connectionString)
        {
            var options = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(connectionString))
                return options;

            var parts = connectionString.Split(';');
            for (var index = 0; index < parts.Length; index++)
            {
                var part = parts[index];
                var pos = part.IndexOf('=');
                if (pos < 0)
                    continue;

                var key = part.Substring(0, pos).Trim();
                var value = part.Substring(pos + 1);

                if (value.Length == 0 && key == "ColumnsSeparator" && index + 1 < parts.Length &&
                    parts[index + 1].Length == 0)
                {
                    value = ";";
                    index++;
                }

                options[key] = value;
            }

            return options;
        }

        /// <summary>
        /// Reads the types of the columns of a CSV file: Name,Price(Float),Date(DateTime).
        /// </summary>
        private void ParseCsvColumns(string columns)
        {
            foreach (var column in columns.Split(','))
            {
                var name = column.Trim();
                var type = typeof(string);
                var pos = name.IndexOf('(');
                if (pos > 0 && name.EndsWith(")"))
                {
                    type = GetCsvColumnType(name.Substring(pos + 1, name.Length - pos - 2));
                    name = name.Substring(0, pos).Trim();
                }

                if (name.Length > 0)
                    columnTypes[name] = type;
            }
        }

        private static Type GetCsvColumnType(string typeName)
        {
            switch (typeName.Trim().ToLowerInvariant())
            {
                case "integer":
                case "int":
                case "int32":
                    return typeof(int);

                case "int64":
                case "long":
                    return typeof(long);

                case "float":
                case "double":
                    return typeof(double);

                case "decimal":
                    return typeof(decimal);

                case "datetime":
                case "date":
                    return typeof(DateTime);

                case "boolean":
                case "bool":
                    return typeof(bool);

                default:
                    return typeof(string);
            }
        }

        private void WarnEncryptedConnection(XmlNode baseNode, XmlNode node)
        {
            ThrowError(null, null, $"{baseNode.Name}: the connection string is encrypted ({node.Name}) " +
                "and cannot be read, set the connection of the database by hand.");
        }

        /// <summary>
        /// Adds the fields the report reads to the data source: a field of the data keeps its name in the
        /// source, a calculated field becomes a calculated column.
        /// </summary>
        private void AddColumns(StiDataSource dataSource, StiReport report)
        {
            // The formulas are converted first: a formula can read a field that no control reads.
            var calcColumns = new List<StiCalcDataColumn>();

            foreach (var calcField in calcFields)
            {
                var name = GetFieldName(calcField.Key);
                var value = ConvertFormula(calcField.Value, report);

                calcColumns.Add(new StiCalcDataColumn(name, calcField.Key, typeof(object), value));
            }

            var xmlPathFields = new List<string>();

            foreach (var field in fields.ToList())
            {
                if (calcFields.ContainsKey(field))
                    continue;

                if (xmlTablePath != null && xmlTablePath.Count > 0 && field.Contains("/"))
                {
                    xmlPathFields.Add(field);
                    continue;
                }

                AddDataColumn(dataSource, field);
            }

            // The columns of the row are added first: a path joins the tables by the columns of the row.
            foreach (var field in xmlPathFields)
            {
                var calcColumn = CreateXmlPathColumn(field, report);
                if (calcColumn != null)
                {
                    calcColumns.Add(calcColumn);
                }
                else
                {
                    ThrowError(null, null, $"The XPath '{field}' of the field is not supported.");
                    AddDataColumn(dataSource, field);
                }
            }

            foreach (var calcColumn in calcColumns)
            {
                dataSource.Columns.Add(calcColumn);
            }
        }

        private void AddDataColumn(StiDataSource dataSource, string field)
        {
            Type type;
            if (!columnTypes.TryGetValue(field, out type))
                type = typeof(object);

            dataSource.Columns.Add(new StiDataColumn(field, fieldNames[field], field, type));
        }
        #endregion

        #region XmlDataSource
        /// <summary>
        /// The path of the elements of the rows from the root of the file. A pattern that starts anywhere
        /// (//ITEM) is looked up in the file; without the file its steps are taken as the path from the root.
        /// </summary>
        private List<string> GetXmlTablePath(string path, string pattern)
        {
            var steps = ParseXmlPattern(pattern);
            if (steps.Count == 0)
            {
                ThrowError(null, null, $"The XPath '{pattern}' of the XML data source is not supported.");
                return steps;
            }

            var isAnywhere = pattern.TrimStart('(').StartsWith("//");
            var file = FindDataFile(path);

            if (file != null)
            {
                var found = FindXmlElementPath(file, steps, isAnywhere);
                if (found != null)
                    return found;

                ThrowError(null, null, $"No element of the XPath '{pattern}' is found in the file '{path}'.");
            }
            else if (isAnywhere)
            {
                ThrowError(null, null, $"The XML file '{path}' is not found: the table of the XPath '{pattern}' " +
                    $"is taken as '{GetXmlTableName(steps)}', check it in the data source.");
            }

            return steps;
        }

        /// <summary>
        /// The names of the elements of an XPath without the predicates: (//A/B)[1]/C gives A, B, C.
        /// </summary>
        private static List<string> ParseXmlPattern(string pattern)
        {
            var text = Regex.Replace(pattern ?? string.Empty, @"\[[^\]]*\]", string.Empty)
                .Replace("(", string.Empty)
                .Replace(")", string.Empty);

            var steps = text.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(step => step.Trim())
                .ToList();

            var isSupported = steps.All(step =>
                step != "*" && step != "." && step != ".." && !step.Contains(":") && !step.StartsWith("@"));

            if (!isSupported)
                return new List<string>();

            return steps;
        }

        /// <summary>
        /// Reads the structure of the file to the first element that matches the steps of the pattern.
        /// </summary>
        private static List<string> FindXmlElementPath(string file, List<string> steps, bool isAnywhere)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                IgnoreComments = true
            };

            var stack = new List<string>();

            try
            {
                using (var reader = XmlReader.Create(file, settings))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.EndElement)
                        {
                            stack.RemoveAt(stack.Count - 1);
                            continue;
                        }

                        if (reader.NodeType != XmlNodeType.Element)
                            continue;

                        stack.Add(reader.LocalName);

                        if (IsXmlPathMatch(stack, steps, isAnywhere))
                            return stack.ToList();

                        if (reader.IsEmptyElement)
                            stack.RemoveAt(stack.Count - 1);
                    }
                }
            }
            catch (XmlException)
            {
            }
            catch (IOException)
            {
            }

            return null;
        }

        private static bool IsXmlPathMatch(List<string> stack, List<string> steps, bool isAnywhere)
        {
            if (stack.Count < steps.Count || !isAnywhere && stack.Count != steps.Count)
                return false;

            var offset = stack.Count - steps.Count;
            for (var index = 0; index < steps.Count; index++)
            {
                if (stack[offset + index] != steps[index])
                    return false;
            }

            return true;
        }

        private static string GetXmlTableName(List<string> path)
        {
            return string.Join("_", path);
        }

        /// <summary>
        /// Looks up a data file: the path itself, the path from the folder of the report, the name of the file
        /// in the folder of the report. An address of the web is not read.
        /// </summary>
        private string FindDataFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || path.Contains("://"))
                return null;

            var candidates = new List<string>();

            try
            {
                if (Path.IsPathRooted(path))
                    candidates.Add(path);

                if (dataFolder != null)
                {
                    candidates.Add(Path.Combine(dataFolder, path));
                    candidates.Add(Path.Combine(dataFolder, Path.GetFileName(path.Replace('\\', '/'))));
                }
            }
            catch (ArgumentException)
            {
            }

            return candidates.FirstOrDefault(File.Exists);
        }

        /// <summary>
        /// A field of XML that is an XPath from the row: ../NUMBER reads the parent element, TOOL/NAME reads
        /// a child element. The field becomes a calculated column that reads the related table.
        /// </summary>
        private StiCalcDataColumn CreateXmlPathColumn(string field, StiReport report)
        {
            var steps = field.Split('/');
            var current = xmlTablePath.ToList();
            var source = xmlSources[GetXmlTableName(current)];
            var relations = new List<string>();

            for (var index = 0; index < steps.Length - 1; index++)
            {
                var step = steps[index].Trim();

                if (step == "." || step.Length == 0)
                    continue;

                if (step == "..")
                {
                    if (current.Count < 2)
                        return null;

                    var child = source;
                    var childElement = current[current.Count - 1];
                    current.RemoveAt(current.Count - 1);
                    source = GetXmlSource(current, report);

                    relations.Add(GetXmlRelation(report, source, child, GetXmlColumn(source, childElement),
                        GetXmlColumn(child, "relationId")));
                }
                else
                {
                    if (step.StartsWith("@") || step.Contains(":") || step.Contains("["))
                        return null;

                    var parent = source;
                    current.Add(step);
                    source = GetXmlSource(current, report);

                    // The child element is one for the row: its table is the parent of the row in the relation.
                    relations.Add(GetXmlRelation(report, source, parent, GetXmlColumn(source, "relationId"),
                        GetXmlColumn(parent, step)));
                }
            }

            var column = GetXmlColumn(source, steps[steps.Length - 1].Trim());
            relations.Insert(0, DataSourceName);
            relations.Add(column);
            var value = string.Join(".", relations);

            return new StiCalcDataColumn(fieldNames[field], field, typeof(object), value);
        }

        private StiDataSource GetXmlSource(List<string> path, StiReport report)
        {
            var tableName = GetXmlTableName(path);

            StiDataSource source;
            if (xmlSources.TryGetValue(tableName, out source))
                return source;

            var name = CreateDataSourceName(path[path.Count - 1], report);
            source = new StiDataTableSource(XmlDatabaseName + "." + tableName, name, name);

            report.Dictionary.DataSources.Add(source);
            xmlSources[tableName] = source;

            return source;
        }

        /// <summary>
        /// Returns the name of the column of the source that reads the column of the table, adds the column.
        /// </summary>
        private static string GetXmlColumn(StiDataSource source, string nameInSource)
        {
            foreach (StiDataColumn column in source.Columns)
            {
                if (column.NameInSource == nameInSource)
                    return column.Name;
            }

            var baseName = StiNameValidator.CorrectName(nameInSource);
            var name = baseName;
            var index = 1;

            while (source.Columns.Contains(name))
            {
                name = baseName + index++;
            }

            source.Columns.Add(new StiDataColumn(nameInSource, name, nameInSource, typeof(object)));
            return name;
        }

        private static string GetXmlRelation(StiReport report, StiDataSource parent, StiDataSource child,
            string parentColumn, string childColumn)
        {
            foreach (StiDataRelation relation in report.Dictionary.Relations)
            {
                if (relation.ParentSource == parent && relation.ChildSource == child)
                    return relation.Name;
            }

            // The name differs from the names of the columns: a column of the row has the name of the element.
            var baseName = StiNameValidator.CorrectName(parent.Name) + "Relation";
            var name = baseName;
            var index = 1;

            while (report.Dictionary.Relations.Contains(name))
            {
                name = baseName + index++;
            }

            report.Dictionary.Relations.Add(new StiDataRelation(name, name, name, parent, child,
                new[] { parentColumn }, new[] { childColumn }));

            return name;
        }

        private static string CreateDataSourceName(string baseName, StiReport report)
        {
            baseName = StiNameValidator.CorrectName(baseName);
            var name = baseName;
            var index = 1;

            while (report.Dictionary.DataSources.Contains(name) || name == DataSourceName)
            {
                name = baseName + index++;
            }

            return name;
        }
        #endregion

        #region CalculatedFields
        private void ProcessCalculatedFields(XmlNode baseNode)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                if (node.NodeType != XmlNodeType.Element)
                    continue;

                var name = node.Attributes?["Name"]?.Value;
                if (node.Name != "Field" || string.IsNullOrEmpty(name))
                {
                    ThrowError(baseNode.Name, node.Name);
                    continue;
                }

                calcFields[name] = node.Attributes["Formula"]?.Value ?? string.Empty;
                GetFieldName(name);
            }
        }
        #endregion

        #region ReportComponentTray
        private void ProcessReportComponentTray(XmlNode baseNode, StiReport report)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {

                    //case "":
                    //    //ignored or not implemented yet
                    //    break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
        }
        #endregion

        #region PageSettings
        private bool ProcessPageSettings(XmlNode baseNode, StiReport report, StiPage page)
        {
            if (baseNode.Attributes["Orientation"] != null)
            {
                if (baseNode.Attributes["Orientation"].Value == "2") page.Orientation = StiPageOrientation.Landscape;
            }

            bool pageSettingsUsed = false;
            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {

                    case "LeftMargin":
                        page.Margins.Left = ToHi(node.Value);
                        pageSettingsUsed = true;
                        break;
                    case "RightMargin":
                        page.Margins.Right = ToHi(node.Value);
                        pageSettingsUsed = true;
                        break;
                    case "TopMargin":
                        page.Margins.Top = ToHi(node.Value);
                        pageSettingsUsed = true;
                        break;
                    case "BottomMargin":
                        page.Margins.Bottom = ToHi(node.Value);
                        pageSettingsUsed = true;
                        break;


                    case "Orientation":
                        //ignored
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
            return pageSettingsUsed;
        }
        #endregion

        #region StyleSheet
        private void ProcessStyleSheet(XmlNode baseNode, StiReport report)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "Style":
                        ProcessStyle(node);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }

            // A style of the report has all the properties of its parents, as the controls of the class get them.
            foreach (var styleName in styleSheet.Keys)
            {
                var style = ParseStringToStyle(ToStyleString(GetStyleProperties(styleName)), new StiTextOptions());
                style.Name = styleName;
                report.Styles.Add(style);
            }
        }

        private void ProcessStyle(XmlNode baseNode)
        {
            string styleName = null;
            string value = null;
            string parent = null;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        styleName = node.Value;
                        break;

                    case "Value":
                        value = node.Value;
                        break;

                    case "Parent":
                        parent = node.Value;
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            if (styleName == null)
                return;

            styleSheet[styleName] = ParseStyleString(value);

            if (!string.IsNullOrEmpty(parent))
                styleParents[styleName] = parent;
        }

        /// <summary>
        /// The properties of a style with the properties of its parents. Every style is based on the style
        /// Normal, a style without the parent too.
        /// </summary>
        private Dictionary<string, string> GetStyleProperties(string styleName)
        {
            var chain = new List<string>();
            var name = styleName;

            while (name != null && styleSheet.ContainsKey(name) && !chain.Contains(name))
            {
                chain.Insert(0, name);

                string parent;
                if (!styleParents.TryGetValue(name, out parent))
                    parent = name == NormalStyleName ? null : NormalStyleName;

                name = parent;
            }

            var properties = new Dictionary<string, string>();

            foreach (var item in chain)
            {
                foreach (var property in styleSheet[item])
                {
                    properties[property.Key] = property.Value;
                }
            }

            return properties;
        }

        /// <summary>
        /// Applies the style of a control: the class of the control (Normal when there is no class) with the
        /// properties of the attribute Style over it. The control keeps the class as its style when it has
        /// no own properties, otherwise the style of the report would override them while rendering.
        /// </summary>
        private void ApplyStyle(XmlNode baseNode, StiComponent component)
        {
            var className = baseNode.Attributes["ClassName"]?.Value;
            var inline = baseNode.Attributes["Style"]?.Value;

            var properties = GetStyleProperties(className ?? NormalStyleName);

            foreach (var property in ParseStyleString(inline))
            {
                properties[property.Key] = property.Value;
            }

            var text = component as StiText;
            var textOptions = text != null ? text.TextOptions : new StiTextOptions();
            var style = ParseStringToStyle(ToStyleString(properties), textOptions);
            style.SetStyleToComponent(component);

            string shrinkToFit;
            if (text != null && properties.TryGetValue("ddo-shrink-to-fit", out shrinkToFit) &&
                shrinkToFit.Equals("true", StringComparison.OrdinalIgnoreCase))
            {
                text.ShrinkFontToFit = true;
            }

            if (className != null && string.IsNullOrWhiteSpace(inline) && styleSheet.ContainsKey(className))
                component.ComponentStyle = className;
        }

        /// <summary>
        /// Splits the properties of a style: font-size: 10pt; font-weight: bold.
        /// </summary>
        private static Dictionary<string, string> ParseStyleString(string styleString)
        {
            var properties = new Dictionary<string, string>();
            if (string.IsNullOrEmpty(styleString))
                return properties;

            foreach (var part in styleString.Split(';'))
            {
                var pos = part.IndexOf(':');
                if (pos <= 0)
                    continue;

                var name = part.Substring(0, pos).Trim();
                var value = part.Substring(pos + 1).Trim();

                // A broken value of the designer of ActiveReports, border-bottom-style: : : solid.
                value = value.TrimStart(':', ' ');

                if (name.Length > 0)
                    properties[name] = value;
            }

            return properties;
        }

        private static string ToStyleString(Dictionary<string, string> properties)
        {
            return string.Join("; ", properties.Select(property => property.Key + ": " + property.Value));
        }

        /// <summary>
        /// Sets a side of the padding of a text, the padding is written in pixels.
        /// </summary>
        private static void SetPadding(StiText text, string side, double pixels)
        {
            var value = Math.Round(pixels * 100 / 96, 2);
            var margins = text.Margins;

            text.Margins = new StiMargins(
                side == "PaddingLeft" ? value : margins.Left,
                side == "PaddingRight" ? value : margins.Right,
                side == "PaddingTop" ? value : margins.Top,
                side == "PaddingBottom" ? value : margins.Bottom);
        }
        #endregion

        #region Parameters
        private void ProcessParameters(XmlNode baseNode, StiReport report)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {

                    case "Parameter":
                        ProcessParameter(node, report);
                        break;

                    //case "":
                    //    //ignored or not implemented yet
                    //    break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
        }

        private void ProcessParameter(XmlNode baseNode, StiReport report)
        {
            string name = null;
            string defaultValue = null;
            string prompt = null;
            var promptUser = false;
            Type type = null;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Key":
                        name = node.Value;
                        break;

                    case "DefaultValue":
                        defaultValue = node.Value;
                        break;

                    case "Prompt":
                        prompt = node.Value;
                        break;

                    case "PromptUser":
                        promptUser = IsTrue(node.Value);
                        break;

                    case "DataType":
                        type = GetParameterType(node.Value);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }

            if (name != null)
                SetParameter(report, name, type, defaultValue, prompt, promptUser);
        }

        /// <summary>
        /// Replaces the parameters of a query, &lt;%Name|Prompt|DefaultValue|Type|PromptUser%&gt;, by the
        /// variables of the report. A parameter of a subreport takes its value from the field of the main
        /// report with its name: the variable keeps the query valid while it has no value.
        /// </summary>
        private string ConvertSqlParameters(string sql, StiReport report)
        {
            if (string.IsNullOrEmpty(sql) || !sql.Contains("<%"))
                return sql;

            return sqlParameterRegex.Replace(sql, match => ConvertSqlParameter(match, report));
        }

        private string ConvertSqlParameter(Match match, StiReport report)
        {
            var parts = match.Groups["body"].Value.Split('|');
            var name = parts[0].Trim();
            if (name.Length == 0)
                return match.Value;

            var prompt = parts.Length > 1 ? parts[1].Trim() : null;
            var defaultValue = parts.Length > 2 ? parts[2].Trim() : string.Empty;
            var type = parts.Length > 3 ? GetParameterType(parts[3].Trim()) : null;
            var promptUser = parts.Length > 4 && IsTrue(parts[4].Trim());

            var quote = match.Groups["quote"].Value;
            int number;

            // A parameter outside of the quotes is a number as a rule: zero keeps the query valid.
            var isNumber = defaultValue.Length == 0 ||
                int.TryParse(defaultValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out number);

            if (type == null && quote.Length == 0 && isNumber)
            {
                type = typeof(int);
                if (defaultValue.Length == 0)
                    defaultValue = "0";
            }

            if (string.IsNullOrEmpty(prompt))
                prompt = null;

            var variable = SetParameter(report, name, type, defaultValue, prompt, promptUser);

            return quote + "{" + variable.Name + "}" + quote;
        }

        private StiVariable SetParameter(StiReport report, string name, Type type, string defaultValue, string prompt,
            bool promptUser)
        {
            name = StiNameValidator.CorrectName(name);

            var variable = report.Dictionary.Variables[name];
            if (variable == null)
            {
                variable = new StiVariable("Parameters", name, type ?? typeof(string));
                report.Dictionary.Variables.Add(variable);
            }
            else if (type != null)
            {
                variable.Type = type;
            }

            if (prompt != null)
                variable.Alias = prompt;

            if (promptUser)
                variable.RequestFromUser = true;

            if (defaultValue != null)
                SetParameterValue(variable, defaultValue);

            return variable;
        }

        private static void SetParameterValue(StiVariable variable, string value)
        {
            var culture = CultureInfo.InvariantCulture;
            int intValue;
            DateTime dateValue;

            if (variable.Type == typeof(int) && int.TryParse(value, NumberStyles.Integer, culture, out intValue))
                variable.ValueObject = intValue;

            else if (variable.Type == typeof(DateTime) &&
                DateTime.TryParse(value, culture, DateTimeStyles.None, out dateValue))
                variable.ValueObject = dateValue;

            else if (variable.Type == typeof(bool))
                variable.ValueObject = IsTrue(value);

            else
                variable.Value = value;
        }

        /// <summary>
        /// The type of a parameter: a number of the attribute DataType (0 is a text, 1 is a date, 2 is a boolean)
        /// or a letter of a parameter of a query (S, D, B).
        /// </summary>
        private static Type GetParameterType(string value)
        {
            switch (value.ToUpperInvariant())
            {
                case "1":
                case "D":
                case "DATE":
                    return typeof(DateTime);

                case "2":
                case "B":
                case "BOOLEAN":
                    return typeof(bool);

                case "0":
                case "S":
                case "STRING":
                    return typeof(string);

                default:
                    return null;
            }
        }

        private static bool IsTrue(string value)
        {
            return value == "1" || value.Equals("True", StringComparison.OrdinalIgnoreCase);
        }
        #endregion

        #region Style

        private static StiTextHorAlignment ParseTextAlign(string alignAttribute)
        {
            switch (alignAttribute)
            {
                case "center":
                    return StiTextHorAlignment.Center;

                case "right":
                    return StiTextHorAlignment.Right;

                case "justify":
                    return StiTextHorAlignment.Width;
            }
            return StiTextHorAlignment.Left;
        }

        private static StiVertAlignment ParseVerticalAlign(string alignAttribute)
        {
            switch (alignAttribute)
            {
                case "middle":
                    return StiVertAlignment.Center;

                case "bottom":
                    return StiVertAlignment.Bottom;
            }
            return StiVertAlignment.Top;
        }

        /// <summary>
        /// The weight of a font is bold when it is the word bold or bolder or a number from 600.
        /// </summary>
        private static bool IsBoldWeight(string value)
        {
            int weight;
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out weight))
                return weight >= 600;

            return value.Contains("bold");
        }

        private StiStyle ParseStringToStyle(string styleString, StiTextOptions textOptions)
        {
            StiStyle style = new StiStyle();
            style.Font = new Font("Arial", 10);
            style.AllowUseBorderFormatting = false;
            style.AllowUseBorderSides = false;
            style.AllowUseBrush = true;
            style.AllowUseFont = true;
            style.AllowUseHorAlignment = true;
            style.AllowUseImage = false;
            style.AllowUseTextBrush = true;
            style.AllowUseVertAlignment = true;

            string[] parts = styleString.Split(new char[] { ';' });
            foreach (string part in parts)
            {
                int indexPair = part.IndexOf(":");
                if (indexPair != -1)
                {
                    string attributeName = part.Substring(0, indexPair).Trim();
                    string attributeValue = part.Substring(indexPair + 1).Trim();
                    switch (attributeName)
                    {
                        case "background-color":
                            style.Brush = new StiSolidBrush(ParseStyleColor(attributeValue));
                            break;
                        case "color":
                            style.TextBrush = new StiSolidBrush(ParseStyleColor(attributeValue));
                            break;

                        case "font-family":
                            if (attributeValue.StartsWith("'") && attributeValue.EndsWith("'")) attributeValue = attributeValue.Substring(1, attributeValue.Length - 2);
                            style.Font = StiFontUtils.ChangeFontName(style.Font, attributeValue);
                            break;
                        case "font-size":
                            style.Font = StiFontUtils.ChangeFontSize(style.Font, (float)ParseDouble(attributeValue.Substring(0, attributeValue.Length - 2)));
                            break;
                        case "font-style":
                            if (attributeValue.Contains("italic")) style.Font = StiFontUtils.ChangeFontStyleItalic(style.Font, true);
                            break;
                        case "font-weight":
                            if (IsBoldWeight(attributeValue))
                                style.Font = StiFontUtils.ChangeFontStyleBold(style.Font, true);

                            break;
                        case "text-decoration":
                            if (attributeValue.Contains("underline")) style.Font = StiFontUtils.ChangeFontStyleUnderline(style.Font, true);
                            if (attributeValue.Contains("line-through")) style.Font = StiFontUtils.ChangeFontStyleStrikeout(style.Font, true);
                            break;

                        case "text-align":
                            style.HorAlignment = ParseTextAlign(attributeValue);
                            break;
                        case "vertical-align":
                            style.VertAlignment = ParseVerticalAlign(attributeValue);
                            break;

                        case "white-space":
                            if (attributeValue.Contains("nowrap"))
                            {
                                textOptions.WordWrap = false;
                            }
                            break;

                        case "ddo-font-vertical":
                        case "ddo-char-set":
                            //not implemented yet
                            break;

                        // The text of a control has no such properties or they do not change it.
                        case "ddo-shrink-to-fit":
                        case "ddo-wrap-mode":
                        case "ddo-can-grow":
                        case "ddo-can-shrink":
                        case "text-justify":
                        case "font-variant":
                        case "font-stretch":
                        case "font-size-adjust":
                        case "background-repeat":
                        case "background-attachment":
                        case "background-image":
                        case "background-x-position":
                        case "background-y-position":
                        case "opacity":
                        case "word-spacing":
                        case "letter-spacing":
                        case "text-transform":
                        case "text-indent":
                        case "unicode-bidi":
                        case "line-height":
                            break;

                        //case "":
                        //    //ignored
                        //    break;

                        default:
                            ThrowError("Style", attributeName);
                            break;
                    }
                }
            }

            return style;
        }

        private static Hashtable HtmlNameToColor = null;

        private static Color ParseStyleColor(string colorAttribute)
        {
            Color color = Color.Transparent;
            if (colorAttribute != null && colorAttribute.Length > 1)
            {
                if (colorAttribute[0] == '#')
                {
                    #region Parse RGB value in hexadecimal notation
                    string colorSt = colorAttribute.Substring(1).ToLowerInvariant();
                    StringBuilder sbc = new StringBuilder();
                    foreach (char ch in colorSt)
                    {
                        if (ch == '0' || ch == '1' || ch == '2' || ch == '3' || ch == '4' || ch == '5' || ch == '6' || ch == '7' ||
                            ch == '8' || ch == '9' || ch == 'a' || ch == 'b' || ch == 'c' || ch == 'd' || ch == 'e' || ch == 'f') sbc.Append(ch);
                    }
                    if (sbc.Length == 3)
                    {
                        colorSt = string.Format("{0}{0}{1}{1}{2}{2}", sbc[0], sbc[1], sbc[2]);
                    }
                    else
                    {
                        colorSt = sbc.ToString();
                    }
                    if (colorSt.Length == 6)
                    {
                        int colorInt = Convert.ToInt32(colorSt, 16);
                        color = Color.FromArgb(0xFF, (colorInt >> 16) & 0xFF, (colorInt >> 8) & 0xFF, colorInt & 0xFF);
                    }
                    #endregion
                }
                else if (colorAttribute.StartsWith("rgb"))
                {
                    #region Parse RGB function
                    string[] colors = colorAttribute.Substring(4, colorAttribute.Length - 5).Split(new char[] { ',' });
                    color = Color.FromArgb(0xFF, int.Parse(colors[0]), int.Parse(colors[1]), int.Parse(colors[2]));
                    #endregion
                }
                else
                {
                    #region Parse color keywords
                    if (HtmlNameToColor == null)
                    {
                        #region Init hashtable
                        string[,] initData = {
                        {"AliceBlue",	    "#F0F8FF"},
                        {"AntiqueWhite",	"#FAEBD7"},
                        {"Aqua",	    "#00FFFF"},
                        {"Aquamarine",	"#7FFFD4"},
                        {"Azure",	    "#F0FFFF"},
                        {"Beige",	    "#F5F5DC"},
                        {"Bisque",	    "#FFE4C4"},
                        {"Black",	    "#000000"},
                        {"BlanchedAlmond",	"#FFEBCD"},
                        {"Blue",	    "#0000FF"},
                        {"BlueViolet",	"#8A2BE2"},
                        {"Brown",	    "#A52A2A"},
                        {"BurlyWood",	"#DEB887"},
                        {"CadetBlue",	"#5F9EA0"},
                        {"Chartreuse",	"#7FFF00"},
                        {"Chocolate",	"#D2691E"},
                        {"Coral",	    "#FF7F50"},
                        {"CornflowerBlue",	"#6495ED"},
                        {"Cornsilk",	"#FFF8DC"},
                        {"Crimson",	    "#DC143C"},
                        {"Cyan",	    "#00FFFF"},
                        {"DarkBlue",	"#00008B"},
                        {"DarkCyan",	"#008B8B"},
                        {"DarkGoldenRod",	"#B8860B"},
                        {"DarkGray",	"#A9A9A9"},
                        {"DarkGrey",	"#A9A9A9"},
                        {"DarkGreen",	"#006400"},
                        {"DarkKhaki",	"#BDB76B"},
                        {"DarkMagenta",	"#8B008B"},
                        {"DarkOliveGreen",	"#556B2F"},
                        {"Darkorange",	"#FF8C00"},
                        {"DarkOrchid",	"#9932CC"},
                        {"DarkRed",	    "#8B0000"},
                        {"DarkSalmon",	"#E9967A"},
                        {"DarkSeaGreen",	"#8FBC8F"},
                        {"DarkSlateBlue",	"#483D8B"},
                        {"DarkSlateGray",	"#2F4F4F"},
                        {"DarkSlateGrey",	"#2F4F4F"},
                        {"DarkTurquoise",	"#00CED1"},
                        {"DarkViolet",	"#9400D3"},
                        {"DeepPink",	"#FF1493"},
                        {"DeepSkyBlue",	"#00BFFF"},
                        {"DimGray",	    "#696969"},
                        {"DimGrey",	    "#696969"},
                        {"DodgerBlue",	"#1E90FF"},
                        {"FireBrick",	"#B22222"},
                        {"FloralWhite",	"#FFFAF0"},
                        {"ForestGreen",	"#228B22"},
                        {"Fuchsia",	    "#FF00FF"},
                        {"Gainsboro",	"#DCDCDC"},
                        {"GhostWhite",	"#F8F8FF"},
                        {"Gold",	    "#FFD700"},
                        {"GoldenRod",	"#DAA520"},
                        {"Gray",	    "#808080"},
                        {"Grey",	    "#808080"},
                        {"Green",	    "#008000"},
                        {"GreenYellow",	"#ADFF2F"},
                        {"HoneyDew",	"#F0FFF0"},
                        {"HotPink",	    "#FF69B4"},
                        {"IndianRed",	"#CD5C5C"},
                        {"Indigo",	    "#4B0082"},
                        {"Ivory",	    "#FFFFF0"},
                        {"Khaki",	    "#F0E68C"},
                        {"Lavender",	"#E6E6FA"},
                        {"LavenderBlush",	"#FFF0F5"},
                        {"LawnGreen",	"#7CFC00"},
                        {"LemonChiffon",	"#FFFACD"},
                        {"LightBlue",	"#ADD8E6"},
                        {"LightCoral",	"#F08080"},
                        {"LightCyan",	"#E0FFFF"},
                        {"LightGoldenRodYellow",	"#FAFAD2"},
                        {"LightGray",	"#D3D3D3"},
                        {"LightGrey",	"#D3D3D3"},
                        {"LightGreen",	"#90EE90"},
                        {"LightPink",	"#FFB6C1"},
                        {"LightSalmon",	"#FFA07A"},
                        {"LightSeaGreen",	"#20B2AA"},
                        {"LightSkyBlue",	"#87CEFA"},
                        {"LightSlateGray",	"#778899"},
                        {"LightSlateGrey",	"#778899"},
                        {"LightSteelBlue",	"#B0C4DE"},
                        {"LightYellow",	"#FFFFE0"},
                        {"Lime",	    "#00FF00"},
                        {"LimeGreen",	"#32CD32"},
                        {"Linen",	    "#FAF0E6"},
                        {"Magenta",	    "#FF00FF"},
                        {"Maroon",	    "#800000"},
                        {"MediumAquaMarine",	"#66CDAA"},
                        {"MediumBlue",	"#0000CD"},
                        {"MediumOrchid",	"#BA55D3"},
                        {"MediumPurple",	"#9370D8"},
                        {"MediumSeaGreen",	"#3CB371"},
                        {"MediumSlateBlue",	"#7B68EE"},
                        {"MediumSpringGreen",	"#00FA9A"},
                        {"MediumTurquoise",	"#48D1CC"},
                        {"MediumVioletRed",	"#C71585"},
                        {"MidnightBlue",	"#191970"},
                        {"MintCream",	"#F5FFFA"},
                        {"MistyRose",	"#FFE4E1"},
                        {"Moccasin",	"#FFE4B5"},
                        {"NavajoWhite",	"#FFDEAD"},
                        {"Navy",	    "#000080"},
                        {"OldLace",	    "#FDF5E6"},
                        {"Olive",	    "#808000"},
                        {"OliveDrab",	"#6B8E23"},
                        {"Orange",	    "#FFA500"},
                        {"OrangeRed",	"#FF4500"},
                        {"Orchid",	    "#DA70D6"},
                        {"PaleGoldenRod",	"#EEE8AA"},
                        {"PaleGreen",	"#98FB98"},
                        {"PaleTurquoise",	"#AFEEEE"},
                        {"PaleVioletRed",	"#D87093"},
                        {"PapayaWhip",	"#FFEFD5"},
                        {"PeachPuff",	"#FFDAB9"},
                        {"Peru",	    "#CD853F"},
                        {"Pink",	    "#FFC0CB"},
                        {"Plum",	    "#DDA0DD"},
                        {"PowderBlue",	"#B0E0E6"},
                        {"Purple",	    "#800080"},
                        {"Red",	        "#FF0000"},
                        {"RosyBrown",	"#BC8F8F"},
                        {"RoyalBlue",	"#4169E1"},
                        {"SaddleBrown",	"#8B4513"},
                        {"Salmon",	    "#FA8072"},
                        {"SandyBrown",	"#F4A460"},
                        {"SeaGreen",	"#2E8B57"},
                        {"SeaShell",	"#FFF5EE"},
                        {"Sienna",	    "#A0522D"},
                        {"Silver",	    "#C0C0C0"},
                        {"SkyBlue",	    "#87CEEB"},
                        {"SlateBlue",	"#6A5ACD"},
                        {"SlateGray",	"#708090"},
                        {"SlateGrey",	"#708090"},
                        {"Snow",	    "#FFFAFA"},
                        {"SpringGreen",	"#00FF7F"},
                        {"SteelBlue",	"#4682B4"},
                        {"Tan",	        "#D2B48C"},
                        {"Teal",	    "#008080"},
                        {"Thistle",	    "#D8BFD8"},
                        {"Tomato",	    "#FF6347"},
                        {"Turquoise",	"#40E0D0"},
                        {"Violet",	    "#EE82EE"},
                        {"Wheat",	    "#F5DEB3"},
                        {"White",	    "#FFFFFF"},
                        {"WhiteSmoke",	"#F5F5F5"},
                        {"Yellow",	    "#FFFF00"},
                        {"YellowGreen",	"#9ACD32"}};

                        HtmlNameToColor = new Hashtable();
                        for (int index = 0; index < initData.GetLength(0); index++)
                        {
                            string key = initData[index, 0].ToLowerInvariant();
                            int colorInt = Convert.ToInt32(initData[index, 1].Substring(1), 16);
                            Color value = Color.FromArgb(0xFF, (colorInt >> 16) & 0xFF, (colorInt >> 8) & 0xFF, colorInt & 0xFF);
                            HtmlNameToColor[key] = value;
                        }
                        #endregion
                    }
                    string colorSt = colorAttribute.ToLowerInvariant();
                    if (HtmlNameToColor.ContainsKey(colorSt))
                    {
                        color = (Color)HtmlNameToColor[colorSt];
                    }
                    #endregion
                }
            }
            return color;
        }

        #endregion

        #region Utils

        private double ToHi(string strValue)
        {
            string stSize = strValue.Trim();
            double factor = 1 / 14.4;
            //if (strValue.EndsWith("cm"))
            //{
            //    stSize = strValue.Substring(0, strValue.Length - 2);
            //    factor = 100 / 2.54;
            //}
            //if (strValue.EndsWith("in"))
            //{
            //    stSize = strValue.Substring(0, strValue.Length - 2);
            //    factor = 100;
            //}
            //if (strValue.EndsWith("pt"))
            //{
            //    stSize = strValue.Substring(0, strValue.Length - 2);
            //    //factor = 100 / 72f;
            //}
            if (stSize.Length == 0)
            {
                ThrowError(null, null, "Expression in SizeType: " + strValue);
                return 0;
            }
            double size = ParseDouble(stSize) * factor;
            return Math.Round(size, 2);
        }

        private static double ParseDouble(string strValue)
        {
            // The layout writes the numbers with the point, the culture of the application does not matter.
            return double.Parse(strValue.Trim().Replace(",", "."), NumberStyles.Float, CultureInfo.InvariantCulture);
        }


        private static Color ParseColor(XmlNode node)
        {
            uint colorValue = (uint)int.Parse(node.Value);
            return Color.FromArgb(0xFF, (int)(colorValue & 0xFF), (int)((colorValue >> 8) & 0xFF), (int)((colorValue >> 16) & 0xFF));
        }


        private static StiPenStyle ParseLineStyle(string styleNumber)
        {
            switch (styleNumber)
            {
                case "0":
                    return StiPenStyle.None;
                case "2":
                    return StiPenStyle.Dash;
                case "3":
                    return StiPenStyle.Dot;
                case "4":
                    return StiPenStyle.DashDot;
                case "5":
                    return StiPenStyle.DashDotDot;
            }
            return StiPenStyle.Solid;
        }

        private static int ParseHexTwoCharToInt(char c1, char c2)
        {
            return ParseHexCharToInt(char.ToLowerInvariant(c1)) * 16 + ParseHexCharToInt(char.ToLowerInvariant(c2));
        }
        private static int ParseHexCharToInt(char ch)
        {
            if (ch <= '9') return (int)ch - (int)'0';
            if (ch == 'a') return 10;
            if (ch == 'b') return 11;
            if (ch == 'c') return 12;
            if (ch == 'd') return 13;
            if (ch == 'e') return 14;
            if (ch == 'f') return 15;
            return 0;
        }

        private void ThrowError(string baseNodeName, string nodeName)
        {
            ThrowError(baseNodeName, nodeName, null);
        }

        private void ThrowError(string baseNodeName, string nodeName, string message1)
        {
            string message = null;
            if (message1 == null)
            {
                message = string.Format("Node not found: {0}.{1}", baseNodeName, nodeName);
            }
            else
            {
                message = string.Format("{0}", message1);
            }
            errorList.Add(message);
        }
        

        public string ConvertExpression(string baseExpression, StiReport report)
        {
            if (baseExpression.StartsWith("param:"))
            {
                string name = baseExpression.Substring(6);
                if (!report.Dictionary.Variables.Contains(name))
                {
                    StiVariable var = new StiVariable("Parameters", name, typeof(string));
                    report.Dictionary.Variables.Add(var);
                }
                return name;
            }

            if (baseExpression.StartsWith("="))
                return ConvertFormula(baseExpression, report);

            return DataSourceName + "." + GetFieldName(baseExpression);
        }

        /// <summary>
        /// Returns the name of the column of a field. The name of a field of ActiveReports can have any symbols:
        /// Customers.CompanyName of a join, TOOL/NAME and @id of XML, a name with a dash or a space.
        /// </summary>
        private string GetFieldName(string field)
        {
            string name;
            if (fieldNames.TryGetValue(field, out name))
                return name;

            var baseName = StiNameValidator.CorrectName(field);
            name = baseName;

            var index = 1;
            while (columnNames.Contains(name))
            {
                name = baseName + index++;
            }

            fields.Add(field);
            fieldNames[field] = name;
            columnNames.Add(name);

            return name;
        }

        /// <summary>
        /// Converts an expression of a field (=UnitPrice * Quantity) or a formula of a calculated field:
        /// the names of the fields get the name of the data source, the rest of the code is kept as is.
        /// </summary>
        public string ConvertFormula(string formula, StiReport report)
        {
            var text = formula.Trim();
            if (text.StartsWith("="))
                text = text.Substring(1);

            text = text.Trim().TrimEnd(';').Trim();

            var sb = new StringBuilder();
            var pos = 0;
            var afterNew = false;

            while (pos < text.Length)
            {
                var ch = text[pos];

                if (ch == '"' || ch == '\'')
                {
                    pos = CopyLiteral(text, pos, sb);
                    continue;
                }

                if (char.IsDigit(ch))
                {
                    while (pos < text.Length && (char.IsLetterOrDigit(text[pos]) || text[pos] == '.'))
                    {
                        sb.Append(text[pos++]);
                    }
                    continue;
                }

                if (!(char.IsLetter(ch) || ch == '_'))
                {
                    sb.Append(ch);
                    pos++;
                    continue;
                }

                var afterDot = PreviousChar(sb) == '.';
                var segments = ReadIdentifierChain(text, ref pos);

                var next = pos;
                while (next < text.Length && char.IsWhiteSpace(text[next]))
                {
                    next++;
                }

                var isCall = next < text.Length && text[next] == '(';

                if (afterDot || afterNew || IsCodeIdentifier(segments[0]))
                    sb.Append(string.Join(".", segments));

                else if (isCall && segments.Count == 1)
                    sb.Append(segments[0]);

                else if (isCall)
                {
                    var field = string.Join(".", segments.Take(segments.Count - 1));
                    sb.Append(DataSourceName).Append('.').Append(GetFieldName(field));
                    sb.Append('.').Append(segments[segments.Count - 1]);
                }
                else
                {
                    sb.Append(DataSourceName).Append('.').Append(GetFieldName(string.Join(".", segments)));
                }

                afterNew = segments.Count == 1 && segments[0] == "new";
            }

            return sb.ToString();
        }

        private static int CopyLiteral(string text, int pos, StringBuilder sb)
        {
            var quote = text[pos];
            sb.Append(text[pos++]);

            while (pos < text.Length)
            {
                var ch = text[pos++];
                sb.Append(ch);

                if (ch == '\\' && pos < text.Length)
                    sb.Append(text[pos++]);

                else if (ch == quote)
                    break;
            }

            return pos;
        }

        private static char PreviousChar(StringBuilder sb)
        {
            for (var index = sb.Length - 1; index >= 0; index--)
            {
                if (!char.IsWhiteSpace(sb[index]))
                    return sb[index];
            }

            return '\0';
        }

        private static List<string> ReadIdentifierChain(string text, ref int pos)
        {
            var segments = new List<string>();

            while (true)
            {
                var start = pos;
                while (pos < text.Length && (char.IsLetterOrDigit(text[pos]) || text[pos] == '_'))
                {
                    pos++;
                }

                segments.Add(text.Substring(start, pos - start));

                var hasNext = pos + 1 < text.Length && text[pos] == '.' &&
                    (char.IsLetter(text[pos + 1]) || text[pos + 1] == '_');

                if (hasNext)
                    pos++;

                else
                    break;
            }

            return segments;
        }

        /// <summary>
        /// The keywords and the types of .NET an expression can use, they are not the fields of the data.
        /// </summary>
        private static bool IsCodeIdentifier(string name)
        {
            switch (name)
            {
                case "null":
                case "true":
                case "false":
                case "new":
                case "this":
                case "typeof":
                case "is":
                case "as":
                case "System":
                case "Math":
                case "Convert":
                case "String":
                case "string":
                case "DateTime":
                case "TimeSpan":
                case "Int32":
                case "Int64":
                case "Double":
                case "Decimal":
                    return true;

                default:
                    return false;
            }
        }
        #endregion

        #region Methods.Import
        public static StiImportResult Import(byte[] bytes)
        {
            return Import(bytes, null);
        }

        /// <summary>
        /// Imports a report of ActiveReports: a section report (RPX) or an RDLX report, XML or JSON.
        /// </summary>
        /// <param name="folder">The folder of the report file, the data files of the report are looked up
        /// in it. May be null.</param>
        public static StiImportResult Import(byte[] bytes, string folder)
        {
            // An RDLX report, XML of ActiveReports.NET or JSON of ActiveReportsJS, has its own import.
            if (StiActiveReportsRdlxHelper.GetFormat(bytes) != StiActiveReportsFormat.Rpx)
                return StiActiveReportsRdlxHelper.Import(bytes, folder);

            var currentCulture = Thread.CurrentThread.CurrentCulture;

            try
            {
                Thread.CurrentThread.CurrentCulture = StiCultureInfo.GetEN(false);

                var report = new StiReport();
                var helper = new StiActiveReportsHelper();
                helper.dataFolder = folder;
                var errors = new List<string>();
                var doc = new XmlDocument();

                using (var stream = new MemoryStream(bytes))
                {
                    doc.Load(stream);
                }

                helper.ProcessRootNode(doc.DocumentElement, report, errors);

                return new StiImportResult(report, errors);
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = currentCulture;
            }
        }
        #endregion

    }
}
