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
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using Stimulsoft.Base;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region Consts
        // The name of the band of the details is known when all the sections are read.
        private const string DataBandPlaceholder = "<%DataBand%>";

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
        // A subreport has its own data source and its own databases, see StiActiveReportsHelper.SubReport.
        private string dataSourceName = "ds";
        private string xmlDatabaseName = "XmlConnection";
        private string layoutName = "the report";
        private string scriptLanguage;
        private StiDataSource layoutDataSource;
        private int subReportDepth;
        private HashSet<string> subReportFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private HashSet<string> existingNames;
        private string namePrefix;
        private List<Tuple<StiSubReport, XmlNode>> subReports = new List<Tuple<StiSubReport, XmlNode>>();
        private Dictionary<string, StiComponent> controlsByName =
            new Dictionary<string, StiComponent>(StringComparer.OrdinalIgnoreCase);
        private Dictionary<string, string> sqlParameters = new Dictionary<string, string>();
        private HashSet<string> createdVariables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private string dataFolder;
        private List<string> xmlTablePath;
        private Dictionary<string, StiDataSource> xmlSources = new Dictionary<string, StiDataSource>();
        private Dictionary<string, Dictionary<string, string>> styleSheet =
            new Dictionary<string, Dictionary<string, string>>();
        private Dictionary<string, string> styleParents = new Dictionary<string, string>();
        private List<StiBand> sectionBands = new List<StiBand>();
        private Dictionary<StiBand, List<double>> pageBreaks = new Dictionary<StiBand, List<double>>();
        private List<Tuple<StiCrossLinePrimitive, StiBand, double>> crossSections =
            new List<Tuple<StiCrossLinePrimitive, StiBand, double>>();
        private Dictionary<StiBand, int> sectionNewPages = new Dictionary<StiBand, int>();
        private List<StiDataBand> fillBands = new List<StiDataBand>();
        private string scriptText;
        private static readonly Regex csHandlerRegex = new Regex(
            @"(?:(?:public|private|protected|internal|static)\s+)*(?:void|bool|object|int|string)\s+" +
            @"(?<name>\w+_\w+)\s*\([^)]*\)\s*\{", RegexOptions.Compiled);
        private static readonly Regex vbHandlerRegex = new Regex(
            @"(?:(?:Public|Private|Protected|Friend|Shared)\s+)*(?:Sub|Function)\s+(?<name>\w+_\w+)\s*\([^)]*\)" +
            @"(?:\s+As\s+[\w.]+)?(?<body>.*?)\bEnd\s+(?:Sub|Function)",
            RegexOptions.Compiled | RegexOptions.Singleline | RegexOptions.IgnoreCase);
        private static readonly Regex csColorMemberRegex = new Regex(
            @"(?:(?:private|public|protected|static|readonly)\s+)*(?:System\.Drawing\.)?Color\s+(?<name>\w+)\s*=" +
            @"\s*(?<value>[^;]+);", RegexOptions.Compiled);
        private static readonly Regex vbColorMemberRegex = new Regex(
            @"(?:Private|Public|Dim|Protected|Shared)\s+(?<name>\w+)\s+As\s+(?:System\.Drawing\.)?Color\s*=" +
            @"\s*(?<value>[^\r\n]+)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex csLocalRegex = new Regex(
            @"\b(?:double|decimal|float|int|long|var|object|string|System\.\w+)\s+(?<name>\w+)\s*=\s*(?<value>[^;]+);",
            RegexOptions.Compiled);
        private static readonly Regex vbLocalRegex = new Regex(
            @"\bDim\s+(?<name>\w+)\s+As\s+[\w.]+\s*=\s*(?<value>[^\r\n]+)",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex csFieldAssignRegex = new Regex(
            @"Fields\s*\[\s*""(?<name>\w+)""\s*\]\s*\.Value\s*=\s*(?<value>[^;]+);", RegexOptions.Compiled);
        private static readonly Regex vbFieldAssignRegex = new Regex(
            @"Fields\s*\(\s*""(?<name>\w+)""\s*\)\s*\.Value\s*=\s*(?<value>[^\r\n]+)", RegexOptions.Compiled);
        private static readonly Regex fieldRefRegex = new Regex(
            @"(?:(?:rpt|this|Me)\s*\.\s*)?Fields\s*[\[\(]\s*""(?<name>[^""]+)""\s*[\]\)]\s*\.\s*Value",
            RegexOptions.Compiled);
        private static readonly Regex controlRefRegex = new Regex(
            @"(?:\(\s*\(\s*[\w.]+\s*\)\s*(?:rpt|this)\.Sections\s*\[\s*""\w+""\s*\]\s*\.Controls\s*\[\s*" +
            @"""(?<sectioned>\w+)""\s*\]\s*\)" +
            @"|(?:DirectCast|CType)\s*\(\s*(?:rpt|Me)\.Sections\s*\(\s*""\w+""\s*\)\s*\.Controls\s*\(\s*" +
            @"""(?<sectioned>\w+)""\s*\)\s*,\s*[\w.]+\s*\)" +
            @"|(?<![\w.])(?:(?:this|Me)\.)?(?<name>\w+))\s*\.\s*(?:Value|Text)\b", RegexOptions.Compiled);
        private static readonly Regex controlAssignRegex = new Regex(
            @"^(?<target>\(\s*\(\s*[\w.]+\s*\)\s*(?:rpt|this)\.Sections\s*\[\s*""\w+""\s*\]\s*\.Controls" +
            @"\s*\[\s*""\w+""\s*\]\s*\)" +
            @"|(?:DirectCast|CType)\s*\(\s*(?:rpt|Me)\.Sections\s*\(\s*""\w+""\s*\)\s*\.Controls\s*\(\s*" +
            @"""\w+""\s*\)\s*,\s*[\w.]+\s*\)" +
            @"|(?:(?:this|Me)\.)?\w+)\s*\.\s*(?:Value|Text)\s*=(?!=)\s*(?<value>.+)$",
            RegexOptions.Compiled | RegexOptions.Singleline);
        private static readonly Regex sectionColorRegex = new Regex(
            @"(?:(?:rpt|this|Me)\.Sections\s*[\[\(]\s*""(?<section>\w+)""\s*[\]\)]|(?:(?:this|Me)\.)?(?<section>\w+))" +
            @"\s*\.\s*BackColor\s*=\s*(?<value>[^;\r\n]+)", RegexOptions.Compiled);
        private static readonly Regex reportInfoRegex =
            new Regex(@"\{(?<name>\w+)(?::(?<format>[^}]*))?\}", RegexOptions.Compiled);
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
            this.sectionBands.Clear();
            this.pageBreaks.Clear();
            this.crossSections.Clear();
            this.sectionNewPages.Clear();
            this.fillBands.Clear();
            this.scriptText = null;
            this.subReports.Clear();
            this.controlsByName.Clear();
            this.sqlParameters.Clear();
            this.createdVariables.Clear();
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

            var culture = rootNode.Attributes["culture"]?.Value;
            if (!string.IsNullOrEmpty(culture))
                report.Culture = culture;

            SetDefaultPageSettings(page);
            ProcessLayout(rootNode, report, page, isSubReport: false);
        }

        /// <summary>
        /// Imports the sections, the data and the script of a layout to a page: the main report to the first
        /// page, a subreport to its own page.
        /// </summary>
        private void ProcessLayout(XmlNode rootNode, StiReport report, StiPage page, bool isSubReport)
        {
            scriptLanguage = rootNode.Attributes["ScriptLang"]?.Value ?? "C#";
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
                    // The page of a subreport is the place of the subreport in its report.
                    case "PageSettings":
                        if (!isSubReport)
                            ProcessPageSettings(node, page);
                        break;
                    case "Parameters":
                        ProcessParameters(node, report);
                        break;

                    case "StyleSheet":
                        ProcessStyleSheet(node, report);
                        break;

                    case "Script":
                        scriptText = node.InnerText;
                        break;

                    // The designer writes an empty watermark when the report has none.
                    case "Watermark":
                        if (node.HasChildNodes || node.Attributes?.Count > 0)
                            ThrowError(rootNode.Name, node.Name);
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

            if (isSubReport)
                RenameSubReportComponents(page);

            #region Check PageSetting
            double printWidth = ToHi(rootNode.Attributes["PrintWidth"].Value);

            // The columns of the details share the width of the report.
            foreach (var dataBand in dataBands.Where(band => band.Columns > 1 && band.ColumnWidth == 0))
            {
                var width = (printWidth - dataBand.ColumnGaps * (dataBand.Columns - 1)) / dataBand.Columns;
                dataBand.ColumnWidth = Math.Round(width, 2);
            }

            if (!isSubReport && page.Margins.Left + page.Margins.Right + printWidth > page.PageWidth * 1.1)
            {
                page.PaperSize = System.Drawing.Printing.PaperKind.Custom;
                page.PageWidth = page.Margins.Left + page.Margins.Right + printWidth;
            }
            #endregion

            ProcessPageBreaks(report, page);
            ProcessCrossSections(report, page);
            ProcessSectionNewPages();
            ProcessFillBands(report, page);
            ConvertScript(report, scriptLanguage);
            // A subreport is joined to the rows of the data source of the layout, not to the data of the code.
            ProcessSubReports(report, hasData: dataSource != null);

            #region Check DataSource
            // The data of a report without a data source is given by the code of the application.
            if (dataSource == null && (fields.Count > 0 || calcFields.Count > 0))
            {
                dataSource = new StiDataTableSource(string.Empty, dataSourceName, dataSourceName);
                report.Dictionary.DataSources.Add(dataSource);
            }

            if (dataSource != null)
            {
                AddColumns(dataSource, report);

                foreach (var dataBand in dataBands)
                {
                    dataBand.DataSourceName = dataSourceName;
                }
            }
            else
            {
                // ActiveReports prints the details of a report without the data once.
                foreach (var dataBand in dataBands)
                {
                    dataBand.CountData = 1;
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

            layoutDataSource = dataSource;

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

            // A section of ActiveReports goes on the next page when it does not fit, unless it is kept together.
            if (!(band is StiPageHeaderBand || band is StiPageFooterBand))
                band.CanBreak = true;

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
                        // The background is drawn only when it is not transparent.
                        if (baseNode.Attributes["BackStyle"]?.Value == "1")
                            band.Brush = new StiSolidBrush(ParseColor(node));
                        break;

                    case "BackStyle":
                        break;

                    case "Visible":
                        if (node.Value == "0")
                            band.Enabled = false;
                        break;

                    case "NewPage":
                        int newPage;
                        if (int.TryParse(node.Value, out newPage) && newPage > 0)
                            sectionNewPages[band] = newPage;
                        break;

                    case "RepeatStyle":
                        // The header is repeated on every page, on every column or both.
                        if (band is StiGroupHeaderBand && node.Value != "0")
                            ((StiGroupHeaderBand)band).PrintOnAllPages = true;
                        break;

                    case "GroupKeepTogether":
                        if (band is StiGroupHeaderBand && node.Value == "1")
                            ((StiGroupHeaderBand)band).KeepGroupHeaderTogether = true;

                        else if (band is StiGroupHeaderBand && node.Value == "2")
                            ((StiGroupHeaderBand)band).KeepGroupTogether = true;
                        break;

                    case "ColumnCount":
                        if (band is StiDataBand)
                            ((StiDataBand)band).Columns = int.Parse(node.Value, CultureInfo.InvariantCulture);
                        break;

                    case "ColumnDirection":
                        if (band is StiDataBand)
                        {
                            ((StiDataBand)band).ColumnDirection = node.Value == "1"
                                ? StiColumnDirection.AcrossThenDown
                                : StiColumnDirection.DownThenAcross;
                        }
                        break;

                    case "ColumnSpacing":
                        if (band is StiDataBand)
                            ((StiDataBand)band).ColumnGaps = ToHi(node.Value);
                        break;

                    case "RepeatToFill":
                        if (band is StiDataBand && node.Value == "1")
                            fillBands.Add((StiDataBand)band);
                        break;

                    // The headers and the footers of the groups are laid out in the columns of the details.
                    case "ColumnLayout":
                        break;

                    case "CanGrow":
                        if (node.Value == "0") band.CanGrow = false;
                        break;
                    case "CanShrink":
                        if (node.Value == "1") band.CanShrink = true;
                        break;

                    case "KeepTogether":
                        if (node.Value == "1")
                            band.CanBreak = false;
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
            sectionBands.Add(band);

            if (!string.IsNullOrEmpty(band.Name))
                controlsByName[band.Name] = band;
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
        /// <summary>
        /// The page of ActiveReports when the layout has no settings: Letter, the margins of one inch.
        /// </summary>
        private static void SetDefaultPageSettings(StiPage page)
        {
            page.PaperSize = PaperKind.Letter;
            page.PageWidth = 850;
            page.PageHeight = 1100;
            page.Margins = new StiMargins(100, 100, 100, 100);
        }

        /// <summary>
        /// The paper and the margins, all in twips. The size of the paper is written for the portrait
        /// orientation, the margins are the margins of the page as it is printed.
        /// </summary>
        private void ProcessPageSettings(XmlNode baseNode, StiPage page)
        {
            if (baseNode.Attributes["Orientation"]?.Value == "2")
                page.Orientation = StiPageOrientation.Landscape;

            var paperSize = baseNode.Attributes["PaperSize"]?.Value;
            var paperWidth = baseNode.Attributes["PaperWidth"]?.Value;
            var paperHeight = baseNode.Attributes["PaperHeight"]?.Value;

            int paperKind;
            if (int.TryParse(paperSize, NumberStyles.Integer, CultureInfo.InvariantCulture, out paperKind))
                page.PaperSize = (PaperKind)paperKind;

            if (!string.IsNullOrEmpty(paperWidth) && !string.IsNullOrEmpty(paperHeight))
            {
                var width = ToHi(paperWidth);
                var height = ToHi(paperHeight);
                var isLandscape = page.Orientation == StiPageOrientation.Landscape;

                page.PageWidth = isLandscape ? height : width;
                page.PageHeight = isLandscape ? width : height;
            }

            var margins = page.Margins;
            var left = margins.Left;
            var right = margins.Right;
            var top = margins.Top;
            var bottom = margins.Bottom;
            double gutter = 0;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "LeftMargin":
                        left = ToHi(node.Value);
                        break;

                    case "RightMargin":
                        right = ToHi(node.Value);
                        break;

                    case "TopMargin":
                        top = ToHi(node.Value);
                        break;

                    case "BottomMargin":
                        bottom = ToHi(node.Value);
                        break;

                    // The space for the binding is added to the left margin.
                    case "GutterMargin":
                        gutter = ToHi(node.Value);
                        break;

                    case "Orientation":
                    case "PaperSize":
                    case "PaperWidth":
                    case "PaperHeight":
                    case "PaperName":
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }

            page.Margins = new StiMargins(left + gutter, right, top, bottom);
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
            // A negative value is a color with its alpha, ARGB; a positive one is written as BGR.
            var argb = int.Parse(node.Value, CultureInfo.InvariantCulture);
            if (argb < 0)
                return Color.FromArgb(argb);

            uint colorValue = (uint)argb;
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
