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
using System.Drawing;
using System.Drawing.Imaging;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Components.ShapeTypes;
using Stimulsoft.Report.Components.TextFormats;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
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

                case "AR.ReportInfo":
                    component = ProcessARReportInfo(baseNode, report, page, band);
                    break;

                case "AR.Shape":
                    component = ProcessARShape(baseNode, report, page, band);
                    break;

                case "AR.ChartControl":
                    component = ProcessARChart(baseNode, report);
                    break;

                case "AR.Barcode":
                    component = ProcessARBarcode(baseNode, report, page, band);
                    break;

                case "AR.PageBreak":
                    component = ProcessARPageBreak(baseNode, band);
                    break;

                case "AR.CrossSectionLine":
                    component = ProcessARCrossSection(baseNode, report, page, band, isBox: false);
                    break;

                case "AR.CrossSectionBox":
                    component = ProcessARCrossSection(baseNode, report, page, band, isBox: true);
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

            // The script finds the controls by their names in the layout, a subreport can rename them.
            if (component != null && !string.IsNullOrEmpty(component.Name))
                controlsByName[component.Name] = component;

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

                // The text is condensed to fit the control, down to the rate in percents.
                case "MinCondenseRate":
                    if (component is StiText && ParseDouble(node.Value) < 100)
                        ((StiText)component).ShrinkFontToFit = true;
                    return true;

                case "HyperLink":
                    if (node.Value.Length > 0)
                        component.Hyperlink.Value = node.Value;
                    return true;

                // A flag of the designer of ActiveReports 2, it does not change the control.
                case "MOD":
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
                        if (baseNode.Attributes["DataField"] == null)
                            component.Text = node.Value;
                        break;

                    case "DataField":
                        component.Text = "{" + ConvertExpression(node.Value, report) + "}";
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

                    // A line anchored to the bottom of the section: the engine moves the components below
                    // a growing text down, the line at the bottom goes with them.
                    case "ANCHORB":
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
            subReports.Add(Tuple.Create(component, baseNode));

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

                    // The report of the subreport is imported with the layout, see ProcessSubReports.
                    case "ReportName":
                    case "DataField":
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
                        // The background is drawn only when it is not transparent.
                        if (baseNode.Attributes["BackStyle"]?.Value == "1")
                            component.BackColor = ParseColor(node);
                        break;

                    case "BackStyle":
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

        #region AR.ReportInfo
        /// <summary>
        /// A text of the information of the report: {PageNumber} of {PageCount}, {RunDateTime:d}.
        /// </summary>
        private StiComponent ProcessARReportInfo(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            var component = new StiText();
            component.CanGrow = true;
            component.WordWrap = true;
            component.Text = ConvertReportInfoFormat(baseNode.Attributes["FormatString"]?.Value);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "FormatString":
                    case "Style":
                        break;

                    // The pages are counted in the group: its header starts the numbers again.
                    case "SummaryGroup":
                        var groupHeader = FindControl(node.Value) as StiGroupHeaderBand;
                        if (groupHeader != null)
                            groupHeader.ResetPageNumber = true;
                        break;

                    case "CanShrink":
                        if (node.Value == "1")
                            component.CanShrink = true;
                        break;

                    default:
                        if (!ProcessCommonControlProperties(node, component))
                            ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }

        private static string ConvertReportInfoFormat(string format)
        {
            // The information shows the date and the time of the run without a format string.
            if (string.IsNullOrEmpty(format))
                format = "{RunDateTime:}";

            return reportInfoRegex.Replace(format, match =>
            {
                var formatString = match.Groups["format"].Value;

                switch (match.Groups["name"].Value)
                {
                    case "PageNumber":
                        return "{PageNumber}";

                    case "PageCount":
                        return "{TotalPageCount}";

                    case "RunDateTime":
                        return formatString.Length == 0
                            ? "{DateTime.Now}"
                            : "{Format(\"{0:" + formatString.Replace("\"", "\\\"") + "}\", DateTime.Now)}";

                    default:
                        return match.Value;
                }
            });
        }
        #endregion

        #region AR.Shape
        /// <summary>
        /// A rectangle, an ellipse or a rectangle with the rounded corners; the shape is filled only when
        /// its background is not transparent.
        /// </summary>
        private StiComponent ProcessARShape(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            var component = new StiShape();
            component.BorderColor = Color.Black;
            component.Size = 1;
            component.Brush = new StiSolidBrush(Color.Transparent);

            var shape = baseNode.Attributes["Shape"]?.Value;
            var radius = baseNode.Attributes["RoundingRadius"]?.Value;
            var isOpaque = baseNode.Attributes["BackStyle"]?.Value == "1";

            if (shape == "1")
            {
                component.ShapeType = new StiOvalShapeType();
            }
            else if (shape == "2")
            {
                var roundedShape = new StiRoundedRectangleShapeType();
                if (!string.IsNullOrEmpty(radius))
                    roundedShape.Round = (float)Math.Min(0.5, Math.Max(0.01, ParseDouble(radius) / 100));

                component.ShapeType = roundedShape;
            }
            else
            {
                component.ShapeType = new StiRectangleShapeType();
            }

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Shape":
                    case "RoundingRadius":
                    case "BackStyle":
                        break;

                    case "BackColor":
                        if (isOpaque)
                            component.Brush = new StiSolidBrush(ParseColor(node));
                        break;

                    case "LineColor":
                        component.BorderColor = ParseColor(node);
                        break;

                    case "LineStyle":
                        component.Style = ParseLineStyle(node.Value);
                        break;

                    case "LineWeight":
                        component.Size = (float)ParseDouble(node.Value);
                        break;

                    default:
                        if (!ProcessCommonControlProperties(node, component))
                            ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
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
                        // The background is drawn only when it is not transparent.
                        if (baseNode.Attributes["BackStyle"]?.Value == "1")
                            component.Brush = new StiSolidBrush(ParseColor(node));
                        break;

                    case "BackStyle":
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
    }
}
