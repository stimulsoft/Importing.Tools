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

using Stimulsoft.Base.Drawing;
using Stimulsoft.Report.Chart;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Xml;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The charts: the kind of the series, the columns of their arguments and values, the summary of
    /// the values, the filter, the sorting, the labels, the titles.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Fields
        // "SUM([Orders.Total])", "COUNT()": the summary of the values of a series by its argument
        private static Regex chartSummaryRegex = new Regex(
            @"^\s*(?<function>SUM|COUNT|AVG|AVERAGE|MIN|MAX)\s*\(\s*(\[(?<field>[^\]]*)\])?\s*\)\s*$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        // the charts which show the detail rows of the row of their band, with the name of the relation
        private Dictionary<StiChart, string> chartRelations = new Dictionary<StiChart, string>();
        #endregion

        #region Methods.Charts
        /// <summary>
        /// Returns a series for the name of a series view of DevExpress, "StackedBarSeriesView". The bars of
        /// a rotated diagram are horizontal.
        /// </summary>
        private static StiSeries CreateChartSeries(string viewName, bool isRotated)
        {
            if (viewName.Contains("Doughnut"))
                return new StiDoughnutSeries();

            if (viewName.Contains("Pie"))
                return new StiPieSeries();

            if (viewName.Contains("FullStackedBar"))
                return isRotated ? (StiSeries)new StiFullStackedBarSeries() : new StiFullStackedColumnSeries();

            if (viewName.Contains("StackedBar"))
                return isRotated ? (StiSeries)new StiStackedBarSeries() : new StiStackedColumnSeries();

            if (viewName.Contains("StackedSplineArea"))
                return new StiStackedSplineAreaSeries();

            if (viewName.Contains("StackedArea"))
                return new StiStackedAreaSeries();

            if (viewName.Contains("SplineArea"))
                return new StiSplineAreaSeries();

            if (viewName.Contains("Area"))
                return new StiAreaSeries();

            if (viewName.Contains("Spline"))
                return new StiSplineSeries();

            if (viewName.Contains("Line"))
                return new StiLineSeries();

            if (viewName.Contains("Point") || viewName.Contains("Bubble"))
                return new StiScatterSeries();

            return isRotated ? (StiSeries)new StiClusteredBarSeries() : new StiClusteredColumnSeries();
        }

        private string GetChartColumn(StiDataSource source, string member)
        {
            if (source == null || string.IsNullOrEmpty(member))
                return string.Empty;

            // several values of a point are written with a separator, the series of the report has one
            var name = member.Split(';')[0].Trim();
            return name.Length > 0 ? ResolveColumn(source, name) ?? string.Empty : string.Empty;
        }

        private static string GetSummaryFunction(string name)
        {
            switch (name.ToUpperInvariant())
            {
                case "COUNT":
                    return "Count";

                case "AVG":
                case "AVERAGE":
                    return "Avg";

                case "MIN":
                    return "Min";

                case "MAX":
                    return "Max";

                default:
                    return "Sum";
            }
        }

        private static Match GetChartSummary(XmlNode seriesNode)
        {
            foreach (XmlNode node in seriesNode.ChildNodes)
            {
                var function = node.Name.EndsWith("SummaryOptions", StringComparison.Ordinal)
                    ? node.Attributes?["SummaryFunction"]?.Value
                    : null;

                if (string.IsNullOrEmpty(function))
                    continue;

                var match = chartSummaryRegex.Match(function);
                if (match.Success)
                    return match;
            }

            return null;
        }

        private string GetChartFilter(XmlNode seriesNode, StiDataSource source, string owner)
        {
            var filter = seriesNode.Attributes["FilterString"]?.Value;
            if (source == null || IsBlankExpression(filter))
                return null;

            var storedSourceName = mainDataSourceName;
            mainDataSourceName = source.Name;
            var expression = TranslateExpression(filter, owner);
            mainDataSourceName = storedSourceName;

            return expression;
        }

        /// <summary>
        /// The summary of a series, "SUM([Total])" by its argument: a series of the report draws a point for
        /// every row of its data, so the rows are grouped by a virtual source. Returns it, or null when
        /// the series has no summary or the columns are not the columns of the source itself.
        /// </summary>
        private StiVirtualSource AddChartSummarySource(StiChart chart, XmlNode seriesNode, StiDataSource source,
            string argumentReference)
        {
            var summary = GetChartSummary(seriesNode);
            var prefix = source != null ? source.Name + "." : null;

            if (summary == null || source == null || !argumentReference.StartsWith(prefix, StringComparison.Ordinal))
                return null;

            var argumentName = argumentReference.Substring(prefix.Length);
            var function = GetSummaryFunction(summary.Groups["function"].Value);
            var valueReference = GetChartColumn(source, summary.Groups["field"].Value);
            var valueName = valueReference.StartsWith(prefix, StringComparison.Ordinal)
                ? valueReference.Substring(prefix.Length)
                : argumentName;

            if (argumentName.IndexOf('.') >= 0 || valueName.IndexOf('.') >= 0)
                return null;

            // the count of the rows needs no field, any other summary does
            if (function != "Count" && valueReference.Length == 0)
                return null;

            var argumentColumn = source.Columns[argumentName];
            var virtualSource = new StiVirtualSource(source.Name, GetFreeDataSourceName($"{chart.Name}Data"));
            virtualSource.Alias = virtualSource.Name;
            virtualSource.GroupColumns = new[] { argumentName };
            virtualSource.Results = new[] { valueName, function, "Value" };
            virtualSource.Columns.Add(new StiDataColumn(argumentName, argumentName,
                argumentColumn != null ? argumentColumn.Type : typeof(object)));
            virtualSource.Columns.Add(new StiDataColumn("Value", "Value",
                function == "Count" ? typeof(long) : typeof(decimal)));

            var filter = GetChartFilter(seriesNode, source, virtualSource.Name);
            if (filter != null)
                virtualSource.Filters.Add(new StiFilter($"{{{filter}}}"));

            report.Dictionary.DataSources.Add(virtualSource);
            return virtualSource;
        }

        /// <summary>
        /// The labels of the points: DevExpress shows them when the series says so, and for a pie when
        /// the series does not say the opposite.
        /// </summary>
        private static void SetChartLabels(StiSeries series, XmlNode seriesNode)
        {
            var visibility = seriesNode.Attributes["LabelsVisibility"]?.Value;
            var isPie = series is StiPieSeries;
            var isVisible = string.Equals(visibility, "True", StringComparison.OrdinalIgnoreCase) ||
                (isPie && string.IsNullOrEmpty(visibility));

            series.ShowSeriesLabels = StiShowSeriesLabels.FromSeries;

            if (!isVisible)
                series.SeriesLabels = new StiNoneLabels();

            else if (isPie)
                series.SeriesLabels = new StiOutsidePieLabels();

            else
                series.SeriesLabels = new StiOutsideEndAxisLabels();
        }

        private static void SetChartSorting(StiSeries series, XmlNode seriesNode)
        {
            var sorting = seriesNode.Attributes["SeriesPointsSorting"]?.Value;
            if (sorting != "Ascending" && sorting != "Descending")
                return;

            var key = seriesNode.Attributes["SeriesPointsSortingKey"]?.Value ?? string.Empty;
            series.SortBy = key.StartsWith("Value", StringComparison.Ordinal)
                ? StiSeriesSortType.Value
                : StiSeriesSortType.Argument;
            series.SortDirection = sorting == "Descending"
                ? StiSeriesSortDirection.Descending
                : StiSeriesSortDirection.Ascending;
        }

        private void AddChartSeries(StiChart chart, XmlNode seriesNode, StiDataSource source, bool isRotated,
            string seriesMember)
        {
            var viewName = FindChild(seriesNode, "View")?.Attributes["TypeNameSerializable"]?.Value ?? string.Empty;
            var series = CreateChartSeries(viewName, isRotated);
            var title = seriesNode.Attributes["Name"]?.Value;

            if (!string.IsNullOrEmpty(title))
                series.CoreTitle = title;

            var valueMember = seriesNode.Attributes["ValueDataMembersSerializable"]?.Value;
            series.ArgumentDataColumn = GetChartColumn(source, seriesNode.Attributes["ArgumentDataMember"]?.Value);
            series.ValueDataColumn = GetChartColumn(source, valueMember);

            // a series for every value of a column
            series.AutoSeriesKeyDataColumn = GetChartColumn(source, seriesMember);

            var summarySource = string.IsNullOrEmpty(seriesMember)
                ? AddChartSummarySource(chart, seriesNode, source, series.ArgumentDataColumn)
                : null;

            if (summarySource != null)
            {
                series.ArgumentDataColumn = $"{summarySource.Name}.{summarySource.GroupColumns[0]}";
                series.ValueDataColumn = $"{summarySource.Name}.Value";

                if (chart.Series.Count == 0)
                    chart.DataSourceName = summarySource.Name;
            }
            else if (chart.Filters.Count == 0)
            {
                // the filter of a series without a summary filters the rows of the chart
                var filter = GetChartFilter(seriesNode, source, chart.Name);
                if (filter != null)
                    chart.Filters.Add(new StiFilter($"{{{filter}}}"));
            }

            if (string.Equals(seriesNode.Attributes["ShowInLegend"]?.Value, "false", StringComparison.OrdinalIgnoreCase))
                series.ShowInLegend = false;

            SetChartLabels(series, seriesNode);
            SetChartSorting(series, seriesNode);

            // the area of the chart is the area of its first series
            if (chart.Series.Count == 0)
                chart.Area = (IStiArea)Activator.CreateInstance(series.GetDefaultAreaType());

            chart.Series.Add(series);
        }

        private static void SetChartAxisTitle(IStiAxis axis, XmlNode diagramNode, string axisName)
        {
            var axisNode = diagramNode != null ? FindChild(diagramNode, axisName) : null;
            var titleNode = axisNode != null ? FindChild(axisNode, "Title") : null;
            var text = titleNode?.Attributes["Text"]?.Value;

            if (axis == null || string.IsNullOrEmpty(text) || IsFalse(titleNode, "Visibility"))
                return;

            axis.Title.Text = text;
        }

        /// <summary>
        /// The data of a chart: its data source, the series which are written one by one, and the template
        /// of the series which are made of the values of a column. Then the look: legend, titles, back color.
        /// </summary>
        private void ProcessChartData(XmlNode chartControlNode, StiChart chart)
        {
            var chartNode = FindChild(chartControlNode, "Chart");
            var dataNode = chartNode != null ? FindChild(chartNode, "DataContainer") : null;
            if (dataNode == null)
                return;

            var reference = chartControlNode.Attributes["DataSource"]?.Value.Replace("#Ref-", string.Empty);
            var member = dataNode.Attributes["DataMember"]?.Value ?? chartControlNode.Attributes["DataMember"]?.Value;

            var sourceName = string.IsNullOrEmpty(reference) && string.IsNullOrEmpty(member)
                ? mainDataSourceName
                : GetDataSourceName(reference ?? dataSourceReference, member ?? string.Empty);
            var source = report.Dictionary.DataSources[sourceName];

            if (source != null)
                chart.DataSourceName = source.Name;

            var diagramNode = FindChild(chartNode, "Diagram");
            var isRotated = IsTrue(diagramNode ?? chartNode, "Rotated");
            var seriesNode = FindChild(dataNode, "SeriesSerializable");

            if (seriesNode != null)
            {
                foreach (XmlNode node in seriesNode.ChildNodes)
                {
                    if (node.NodeType == XmlNodeType.Element)
                        AddChartSeries(chart, node, source, isRotated, null);
                }
            }

            var seriesMember = dataNode.Attributes["SeriesDataMember"]?.Value;
            var templateNode = FindChild(dataNode, "SeriesTemplate");

            if (templateNode != null && !string.IsNullOrEmpty(seriesMember))
                AddChartSeries(chart, templateNode, source, isRotated, seriesMember);

            var legendVisibility = FindChild(chartNode, "Legend")?.Attributes["Visibility"]?.Value;
            if (!string.IsNullOrEmpty(legendVisibility))
                chart.Legend.Visible = string.Equals(legendVisibility, "True", StringComparison.OrdinalIgnoreCase);

            var titleNode = FindChild(chartNode, "Titles")?.FirstChild;
            var title = titleNode?.Attributes?["Text"]?.Value;

            if (!string.IsNullOrEmpty(title) && !IsFalse(titleNode, "Visibility"))
            {
                chart.Title.Text = title;
                chart.Title.Visible = true;
            }

            var axisArea = chart.Area as IStiAxisArea;
            if (axisArea != null)
            {
                SetChartAxisTitle(axisArea.XAxis, diagramNode, "AxisX");
                SetChartAxisTitle(axisArea.YAxis, diagramNode, "AxisY");
            }

            var backColor = chartNode.Attributes["BackColor"]?.Value ?? chartControlNode.Attributes["BackColor"]?.Value;
            if (!string.IsNullOrEmpty(backColor))
                chart.Brush = new StiSolidBrush(ParseStyleColor(backColor));

            // "Categories.Products": the rows of the chart are the detail rows of the row of the band
            string relationName;
            if (source != null && chart.DataSourceName == source.Name &&
                arrayRelations.TryGetValue($"{mainDataSourceName}>{source.Name}", out relationName))
                chartRelations[chart] = relationName;
        }

        /// <summary>
        /// A chart of the detail rows gets its master: the data band which the chart stands on.
        /// </summary>
        private void SetChartMasters(StiDataBand dataBand)
        {
            foreach (StiComponent component in dataBand.GetComponents())
            {
                var chart = component as StiChart;
                string relationName;

                if (chart == null || !chartRelations.TryGetValue(chart, out relationName))
                    continue;

                chart.MasterComponent = dataBand;
                chart.DataRelationName = relationName;
            }
        }
        #endregion
    }
}
