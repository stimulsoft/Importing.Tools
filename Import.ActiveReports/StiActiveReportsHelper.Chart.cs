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
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Chart;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region AR.ChartControl
        /// <summary>
        /// A chart of ActiveReports is written as the serialized properties of the chart control: the series
        /// with their type, the members of the data and the points saved at the design time, the titles,
        /// the legends and the axes of the chart area.
        /// </summary>
        private StiComponent ProcessARChart(XmlNode baseNode, StiReport report)
        {
            var chart = new StiChart();
            chart.Series.Clear();

            foreach (XmlAttribute attribute in baseNode.Attributes)
            {
                if (attribute.Name != "ImageType" && !ProcessCommonControlProperties(attribute, chart))
                    ThrowError(baseNode.Attributes["Type"].Value, "#" + attribute.Name);
            }

            var sourceName = ProcessChartDataSource(baseNode, chart, report);
            var usesSavedPoints = false;

            foreach (XmlNode seriesNode in SelectChildren(baseNode["Series"], "Series"))
            {
                var series = CreateChartSeries(seriesNode, chart.Name);
                if (series == null)
                    continue;

                chart.Series.Add(series);

                // The collection gives a new series its own title, the title of the layout is set after.
                var title = seriesNode["Name"]?.InnerText ?? seriesNode["LegendText"]?.InnerText;
                if (!string.IsNullOrWhiteSpace(title))
                    series.Title.Value = title;

                if (sourceName != null && SetChartSeriesColumns(series, seriesNode, sourceName))
                    continue;

                if (SetChartSeriesPoints(series, seriesNode))
                    usesSavedPoints = true;

                ApplyChartSeriesColors(series, seriesNode);
            }

            // The chart of ActiveReports shows no labels of the values unless a marker asks for them.
            chart.SeriesLabels = new StiNoneLabels();

            ApplyChartTitle(chart, baseNode);
            ApplyChartLegend(chart, baseNode);
            ApplyChartAxisTitles(chart, baseNode);

            if (usesSavedPoints)
            {
                ThrowError(null, null, $"The chart '{chart.Name}' shows the values saved in the layout: its data " +
                    "is given by the code of the application.");
            }

            return chart;
        }

        private static IEnumerable<XmlNode> SelectChildren(XmlNode node, string name)
        {
            if (node == null)
                return Enumerable.Empty<XmlNode>();

            return node.ChildNodes.Cast<XmlNode>().Where(child => child.Name == name);
        }

        /// <summary>
        /// The chart has its own data source: a query of a database. Its columns are the members of the series.
        /// </summary>
        private string ProcessChartDataSource(XmlNode baseNode, StiChart chart, StiReport report)
        {
            var sourcesNode = baseNode["DataSources"];
            if (sourcesNode == null || !sourcesNode.ChildNodes.Cast<XmlNode>().Any(node => node is XmlElement))
                return null;

            if (sourcesNode["XmlDataSource"] != null)
            {
                ThrowError(null, null, $"The XML data source of the chart '{chart.Name}' is not supported.");
                return null;
            }

            var savedName = dataSourceName;
            dataSourceName = CreateDataSourceName(chart.Name + "Data", report);

            var source = ProcessDataSources(sourcesNode, report);
            var sourceName = dataSourceName;
            dataSourceName = savedName;

            if (source == null)
                return null;

            foreach (XmlNode seriesNode in SelectChildren(baseNode["Series"], "Series"))
            {
                foreach (var member in GetChartMembers(seriesNode))
                {
                    var columnName = StiNameValidator.CorrectName(member);
                    if (!source.Columns.Contains(columnName))
                        source.Columns.Add(new StiDataColumn(member, columnName, member, typeof(object)));
                }
            }

            chart.DataSourceName = sourceName;
            return sourceName;
        }

        private static List<string> GetChartMembers(XmlNode seriesNode)
        {
            var members = new List<string>();

            var x = seriesNode["ValueMemberX"]?.InnerText;
            if (!string.IsNullOrWhiteSpace(x))
                members.Add(x.Trim());

            var y = seriesNode["ValueMembersY"]?.InnerText;
            if (!string.IsNullOrWhiteSpace(y))
                members.AddRange(y.Split(';').Select(item => item.Trim()).Where(item => item.Length > 0));

            return members;
        }

        /// <summary>
        /// The series of a chart by the type of ActiveReports.
        /// </summary>
        private StiSeries CreateChartSeries(XmlNode seriesNode, string chartName)
        {
            var type = seriesNode["Type"]?.InnerText ?? "Bar2D";
            var holeSize = seriesNode["Properties"]?["HoleSize"]?.InnerText;
            var hasHole = !string.IsNullOrEmpty(holeSize) && holeSize != "0";

            switch (type)
            {
                case "Bar2D":
                case "Bar3D":
                    return new StiClusteredColumnSeries();

                case "HorizontalBar":
                case "HorizontalBar3D":
                    return new StiClusteredBarSeries();

                case "StackedBar":
                case "StackedBar3D":
                    return new StiStackedColumnSeries();

                case "StackedBar3D100Pct":
                case "StackedBar100Pct":
                    return new StiFullStackedColumnSeries();

                case "Line":
                case "Line3D":
                case "PlotXY":
                    return new StiLineSeries();

                case "Spline":
                case "Spline3D":
                    return new StiSplineSeries();

                case "Area":
                case "Area3D":
                    return new StiAreaSeries();

                case "StackedArea":
                case "StackedArea3D":
                    return new StiStackedAreaSeries();

                case "StackedArea100Pct":
                    return new StiFullStackedAreaSeries();

                case "Pie":
                case "Doughnut":
                    return hasHole ? (StiSeries)new StiDoughnutSeries() : new StiPieSeries();

                case "Pie3D":
                case "Doughnut3D":
                    return hasHole ? (StiSeries)new StiDoughnutSeries() : new StiPie3dSeries();

                case "Point":
                case "Scatter":
                    return new StiScatterSeries();

                case "Bubble":
                case "BubbleXY":
                    return new StiBubbleSeries();

                case "Candle":
                case "HiLoOpenClose":
                    return new StiCandlestickSeries();

                default:
                    ThrowError(null, null, $"The series of the type {type} of the chart '{chartName}' is not " +
                        "supported, the clustered columns are used instead.");
                    return new StiClusteredColumnSeries();
            }
        }

        /// <summary>
        /// The series reads the columns of the data source of the chart: ValueMemberX is the argument,
        /// ValueMembersY are the values, the high, the low, the open and the close of a candle.
        /// </summary>
        private static bool SetChartSeriesColumns(StiSeries series, XmlNode seriesNode, string sourceName)
        {
            var x = seriesNode["ValueMemberX"]?.InnerText?.Trim();
            var values = (seriesNode["ValueMembersY"]?.InnerText ?? string.Empty).Split(';')
                .Select(item => item.Trim()).Where(item => item.Length > 0).ToList();

            if (values.Count == 0)
                return false;

            if (!string.IsNullOrEmpty(x))
                series.ArgumentDataColumn = GetChartColumn(sourceName, x);

            var candle = series as StiCandlestickSeries;
            if (candle != null && values.Count >= 4)
            {
                candle.ValueDataColumnHigh = GetChartColumn(sourceName, values[0]);
                candle.ValueDataColumnLow = GetChartColumn(sourceName, values[1]);
                candle.ValueDataColumnOpen = GetChartColumn(sourceName, values[2]);
                candle.ValueDataColumnClose = GetChartColumn(sourceName, values[3]);
            }
            else
            {
                series.ValueDataColumn = GetChartColumn(sourceName, values[0]);
            }

            ApplyChartSeriesColors(series, seriesNode);
            return true;
        }

        private static string GetChartColumn(string sourceName, string member)
        {
            return sourceName + "." + StiNameValidator.CorrectName(member);
        }

        /// <summary>
        /// The points saved in the layout: the argument is XValue, the values are YValues, four of them for
        /// a candle. A fractional value is an expression, the engine reads the list in the culture of the report.
        /// </summary>
        private static bool SetChartSeriesPoints(StiSeries series, XmlNode seriesNode)
        {
            var points = SelectChildren(seriesNode["Points"], "DataPoint").ToList();
            if (points.Count == 0)
                return false;

            var arguments = points.Select(point => point["XValue"]?.InnerText ?? string.Empty).ToList();
            var values = points.Select(point => (point["YValues"]?.InnerText ?? string.Empty).Split(';')
                .Select(item => item.Trim()).ToArray()).ToList();

            if (arguments.Any(argument => argument.Length > 0))
            {
                series.ListOfArguments.Value = string.Join(";",
                    arguments.Select(argument => argument.Replace(";", ",")));
            }

            var candle = series as StiCandlestickSeries;
            if (candle != null)
            {
                // A candle is drawn at an argument: the points without the arguments get their numbers.
                if (string.IsNullOrEmpty(series.ListOfArguments.Value))
                    series.ListOfArguments.Value = string.Join(";", Enumerable.Range(1, points.Count));

                candle.ListOfValuesHigh.Value = GetChartValues(values, 0);
                candle.ListOfValuesLow.Value = GetChartValues(values, 1);
                candle.ListOfValuesOpen.Value = GetChartValues(values, 2);
                candle.ListOfValuesClose.Value = GetChartValues(values, 3);
            }
            else
            {
                series.ListOfValues.Value = GetChartValues(values, 0);
            }

            return true;
        }

        private static string GetChartValues(List<string[]> values, int index)
        {
            return string.Join(";", values.Select(items => index < items.Length ? ToChartValue(items[index]) : "0"));
        }

        private static string ToChartValue(string value)
        {
            double number;
            if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                return "0";

            if (number == Math.Floor(number) && Math.Abs(number) < 1e15)
                return number.ToString("0", CultureInfo.InvariantCulture);

            return "{" + number.ToString("R", CultureInfo.InvariantCulture) + "}";
        }

        /// <summary>
        /// The colors of a series: the fill of the bars, the areas and the slices, the bodies of the candles.
        /// </summary>
        private static void ApplyChartSeriesColors(StiSeries series, XmlNode seriesNode)
        {
            var properties = seriesNode["Properties"];
            if (properties == null)
                return;

            var applied = false;
            var fill = ParseChartColor(properties["Backdrop"]?["Color"]?.InnerText);
            var candle = series as StiCandlestickSeries;

            if (candle != null)
            {
                var up = ParseChartColor(properties["BodyUpswingBackdrop"]?["Color"]?.InnerText);
                var down = ParseChartColor(properties["BodyDownswingBackdrop"]?["Color"]?.InnerText);

                if (up != null)
                    candle.Brush = new StiSolidBrush(up.Value);

                if (down != null)
                    candle.BrushNegative = new StiSolidBrush(down.Value);

                applied = up != null || down != null;
            }
            else if (fill != null)
            {
                var brushProperty = series.GetType().GetProperty("Brush");
                if (brushProperty != null && brushProperty.PropertyType == typeof(StiBrush))
                {
                    brushProperty.SetValue(series, new StiSolidBrush(fill.Value), null);
                    applied = true;
                }
            }

            if (applied)
                series.AllowApplyStyle = false;
        }

        private static Color? ParseChartColor(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            value = value.Trim();

            var argb = Regex.Match(value, @"^(?<a>\d+),\s*(?<r>\d+),\s*(?<g>\d+),\s*(?<b>\d+)$");
            if (argb.Success)
            {
                return Color.FromArgb(int.Parse(argb.Groups["a"].Value), int.Parse(argb.Groups["r"].Value),
                    int.Parse(argb.Groups["g"].Value), int.Parse(argb.Groups["b"].Value));
            }

            var color = Color.FromName(value);
            return color.IsKnownColor && color.A > 0 ? color : (Color?)null;
        }

        /// <summary>
        /// The first visible title with a text is the title of the chart, at the top or at the bottom.
        /// </summary>
        private static void ApplyChartTitle(StiChart chart, XmlNode baseNode)
        {
            var title = SelectChildren(baseNode["Titles"], "Title").FirstOrDefault(node =>
                node["Visible"]?.InnerText != "False" && !string.IsNullOrWhiteSpace(node["Text"]?.InnerText));

            if (title == null)
                return;

            chart.Title.Text = title["Text"].InnerText;
            chart.Title.Visible = true;

            if (title["Docking"]?.InnerText == "Bottom")
                chart.Title.Dock = StiChartTitleDock.Bottom;

            var font = ParseChartFont(title["Font"]?["Font"]?.InnerText);
            if (font != null)
                chart.Title.Font = font;
        }

        /// <summary>
        /// A font of the chart: "Arial, 14pt" or "Microsoft Sans Serif, 8.25pt, style=Bold".
        /// </summary>
        private static Font ParseChartFont(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            var parts = value.Split(',').Select(part => part.Trim()).ToList();
            var size = parts.Count > 1 ? Regex.Match(parts[1], @"^[\d.]+").Value : string.Empty;

            double points;
            if (!double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out points) || points <= 0)
                points = 10;

            var style = FontStyle.Regular;
            if (value.Contains("Bold"))
                style |= FontStyle.Bold;

            if (value.Contains("Italic"))
                style |= FontStyle.Italic;

            return new Font(parts[0], (float)points, style);
        }

        private static void ApplyChartLegend(StiChart chart, XmlNode baseNode)
        {
            var legend = SelectChildren(baseNode["Legends"], "Legend").FirstOrDefault();
            if (legend == null || chart.Legend == null)
                return;

            chart.Legend.Visible = legend["Visible"]?.InnerText != "False";

            var header = legend["Header"];
            if (header != null && header["Visible"]?.InnerText != "False" &&
                !string.IsNullOrWhiteSpace(header["Text"]?.InnerText))
            {
                chart.Legend.Title = header["Text"].InnerText;
            }
        }

        /// <summary>
        /// The titles of the axes: the categorical axis is the axis of the arguments, the first visible
        /// numerical axis with a title is the axis of the values.
        /// </summary>
        private static void ApplyChartAxisTitles(StiChart chart, XmlNode baseNode)
        {
            var area = chart.Area as IStiAxisArea;
            var chartArea = SelectChildren(baseNode["ChartAreas"], "ChartArea").FirstOrDefault();
            if (area == null || chartArea == null)
                return;

            var axes = SelectChildren(chartArea["Axes"], "Axis")
                .Where(axis => axis["Visible"]?.InnerText != "False")
                .ToList();

            var x = axes.FirstOrDefault(axis => axis["AxisType"]?.InnerText == "Categorical");
            var y = axes.FirstOrDefault(axis => axis["AxisType"]?.InnerText == "Numerical" &&
                !string.IsNullOrWhiteSpace(axis["Title"]?.InnerText));

            if (!string.IsNullOrWhiteSpace(x?["Title"]?.InnerText))
                area.XAxis.Title.Text = x["Title"].InnerText;

            if (y != null)
                area.YAxis.Title.Text = y["Title"].InnerText;
        }
        #endregion
    }
}
