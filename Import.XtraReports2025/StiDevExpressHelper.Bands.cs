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
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

#if NETCORE
using Font = Stimulsoft.Drawing.Font;
#endif

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The groups, the sorting, the sub-bands and the other properties of the bands, the page info.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Fields
        // the level of a group or of a detail report: the level 0 is the nearest one to the detail band
        private Dictionary<StiComponent, int> bandLevels = new Dictionary<StiComponent, int>();
        private Dictionary<StiComponent, List<StiChildBand>> subBands =
            new Dictionary<StiComponent, List<StiChildBand>>();
        // The sorting of the bands of the current level: the fields of the groups go before the fields of the
        // detail band. They wait for the end of the level, the detail band can stand after its groups.
        private List<KeyValuePair<int, List<string>>> groupSorts = new List<KeyValuePair<int, List<string>>>();
        private List<string> detailSorts = new List<string>();
        // the filter of the report or of the detail report which is read now
        private string levelFilter;
        private static Regex formatItemRegex = new Regex(@"\{\s*(\d+)\s*(?:,[^}:]*)?(?::([^}]*))?\}",
            RegexOptions.Compiled);
        #endregion

        #region Methods.Bands
        private static bool IsTrue(XmlNode node, string attributeName)
        {
            return string.Equals(node.Attributes[attributeName]?.Value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private int GetBandLevel(StiComponent band)
        {
            int level;
            return bandLevels.TryGetValue(band, out level) ? level : 0;
        }

        private void SetBandLevel(XmlNode node, StiComponent band)
        {
            int level;
            if (int.TryParse(node.Attributes["Level"]?.Value, out level))
                bandLevels[band] = level;
        }

        private void SetBandProperties(XmlNode node, StiBand band)
        {
            if (string.Equals(node.Attributes["Visible"]?.Value, "false", StringComparison.OrdinalIgnoreCase))
                band.Enabled = false;

            var printOn = node.Attributes["PrintOn"]?.Value ?? string.Empty;
            var skipFirstPage = printOn.Contains("NotWithReportHeader");
            var skipLastPage = printOn.Contains("NotWithReportFooter");

            if (skipFirstPage && skipLastPage)
                band.PrintOn = StiPrintOnType.ExceptFirstAndLastPage;

            else if (skipFirstPage)
                band.PrintOn = StiPrintOnType.ExceptFirstPage;

            else if (skipLastPage)
                band.PrintOn = StiPrintOnType.ExceptLastPage;

            var dynamicBand = band as StiDynamicBand;
            if (dynamicBand != null)
            {
                var pageBreak = node.Attributes["PageBreak"]?.Value ?? string.Empty;
                if (pageBreak.StartsWith("Before", StringComparison.Ordinal))
                {
                    dynamicBand.NewPageBefore = true;
                    dynamicBand.SkipFirst = pageBreak.EndsWith("ExceptFirstEntry", StringComparison.Ordinal);
                }
                else if (pageBreak.StartsWith("After", StringComparison.Ordinal))
                {
                    dynamicBand.NewPageAfter = true;
                }

                if (IsTrue(node, "PrintAtBottom"))
                    dynamicBand.PrintAtBottom = true;
            }

            var groupHeader = band as StiGroupHeaderBand;
            if (groupHeader != null)
            {
                var groupUnion = node.Attributes["GroupUnion"]?.Value;
                groupHeader.PrintOnAllPages = IsTrue(node, "RepeatEveryPage");
                groupHeader.KeepGroupTogether = groupUnion == "WholePage";
                groupHeader.KeepGroupHeaderTogether = groupUnion == "WholePage" || groupUnion == "WithFirstDetail";
            }

            var groupFooter = band as StiGroupFooterBand;
            if (groupFooter != null)
                groupFooter.KeepGroupFooterTogether = node.Attributes["GroupUnion"]?.Value == "WithLastDetail";
        }

        /// <summary>
        /// Returns the item of the sorting of a band for a reference to a column: the path of the column from
        /// the data source of the band, or an expression in braces for anything else.
        /// </summary>
        private string GetSortItem(string reference)
        {
            var prefix = mainDataSourceName + ".";
            var source = report.Dictionary.DataSources[mainDataSourceName];

            if (source != null && reference.StartsWith(prefix, StringComparison.Ordinal))
            {
                var path = reference.Substring(prefix.Length);
                if (path.IndexOf('.') >= 0 || !(source.Columns[path] is StiCalcDataColumn))
                    return path;
            }

            return $"{{{reference}}}";
        }

        private List<string> GetSortItems(XmlNode baseNode, string owner, List<string> references)
        {
            var sorts = new List<string>();

            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var fieldName = node.Attributes?["FieldName"]?.Value;
                if (string.IsNullOrEmpty(fieldName))
                    continue;

                var reference = ResolveField(fieldName);
                if (reference == null)
                {
                    errorList.Add($"The field '{fieldName}' of '{owner}' is not found");
                    continue;
                }

                references?.Add(reference);

                var sortOrder = node.Attributes["SortOrder"]?.Value;
                if (sortOrder == "None")
                    continue;

                sorts.Add(sortOrder == "Descending" ? "DESC" : "ASC");
                sorts.Add(GetSortItem(reference));
            }

            return sorts;
        }

        /// <summary>
        /// The fields of a group: the group changes when any of them changes, and the data are sorted by them.
        /// </summary>
        private void ProcessGroupFields(XmlNode bandNode, StiGroupHeaderBand groupHeader)
        {
            // the data are sorted by the detail band, the fields of all the groups go there in their order
            groupHeader.SortDirection = StiGroupSortDirection.None;

            foreach (XmlNode node in bandNode.ChildNodes)
            {
                if (node.Name != "GroupFields")
                    continue;

                var references = new List<string>();
                var sorts = GetSortItems(node, groupHeader.Name, references);
                groupSorts.Add(new KeyValuePair<int, List<string>>(GetBandLevel(groupHeader), sorts));

                if (references.Count == 1)
                {
                    groupHeader.Condition = new StiGroupConditionExpression($"{{{references[0]}}}");
                }
                else if (references.Count > 1)
                {
                    var condition = new StringBuilder();
                    foreach (var reference in references)
                    {
                        if (condition.Length > 0)
                            condition.Append(" + \"|\" + ");

                        condition.Append($"ToString({reference})");
                    }

                    groupHeader.Condition = new StiGroupConditionExpression($"{{{condition}}}");
                }
            }
        }

        private void ProcessSortFields(XmlNode bandNode, string owner)
        {
            foreach (XmlNode node in bandNode.ChildNodes)
            {
                if (node.Name == "SortFields")
                    detailSorts.AddRange(GetSortItems(node, owner, null));
            }
        }

        private void SetBandFilter(StiDataBand dataBand)
        {
            if (string.IsNullOrWhiteSpace(levelFilter) || string.IsNullOrEmpty(dataBand.DataSourceName))
                return;

            var expression = TranslateExpression(levelFilter, dataBand.Name);
            if (expression != null)
                dataBand.Filters.Add(new StiFilter($"{{{expression}}}"));
        }

        /// <summary>
        /// Gives the sorting of the level to its detail bands: the outer group goes first.
        /// </summary>
        private void ApplySorting(List<StiDataBand> dataBands)
        {
            var sorts = new List<string>();

            foreach (var groupSort in groupSorts.OrderByDescending(s => s.Key))
            {
                sorts.AddRange(groupSort.Value);
            }

            sorts.AddRange(detailSorts);
            groupSorts.Clear();
            detailSorts.Clear();

            if (sorts.Count == 0)
                return;

            foreach (var dataBand in dataBands)
            {
                if (!string.IsNullOrEmpty(dataBand.DataSourceName))
                    dataBand.Sort = sorts.ToArray();
            }
        }

        /// <summary>
        /// Puts the groups in the order of the report: the header of the outer group is the first one, its
        /// footer is the last one. The engine pairs a footer with a header by their places, so a level which
        /// has only one band of the pair gets an empty band.
        /// </summary>
        private void ArrangeGroups(List<StiGroupHeaderBand> headers, List<StiGroupFooterBand> footers)
        {
            if (footers.Count > 0)
            {
                var headerLevels = new HashSet<int>(headers.Select(GetBandLevel));
                var footerLevels = new HashSet<int>(footers.Select(GetBandLevel));
                var maxFooterLevel = footerLevels.Max();

                foreach (var level in headerLevels.Union(footerLevels).ToList())
                {
                    if (!headerLevels.Contains(level))
                    {
                        var header = new StiGroupHeaderBand();
                        header.Name = CheckComponentName("GroupHeader");
                        header.Height = 0;
                        header.SortDirection = StiGroupSortDirection.None;
                        bandLevels[header] = level;
                        headers.Add(header);
                    }

                    if (!footerLevels.Contains(level) && level < maxFooterLevel)
                    {
                        var footer = new StiGroupFooterBand();
                        footer.Name = CheckComponentName("GroupFooter");
                        footer.Height = 0;
                        bandLevels[footer] = level;
                        footers.Add(footer);
                    }
                }
            }

            var sortedHeaders = headers.OrderByDescending(GetBandLevel).ToList();
            var sortedFooters = footers.OrderBy(GetBandLevel).ToList();

            // Only the header which stands right before the rows is kept with the first row. The engine moves
            // an outer header with this flag to the next page together with the headers below it, and the
            // first page stays empty.
            for (var index = 0; index < sortedHeaders.Count - 1; index++)
            {
                sortedHeaders[index].KeepGroupHeaderTogether = false;
            }

            headers.Clear();
            headers.AddRange(sortedHeaders);
            footers.Clear();
            footers.AddRange(sortedFooters);
        }

        private void ArrangeDetailReports(List<StiPanel> panels)
        {
            var sortedPanels = panels.OrderBy(GetBandLevel).ToList();

            panels.Clear();
            panels.AddRange(sortedPanels);
        }

        /// <summary>
        /// The sub-bands of a band are printed after it, as the child bands do.
        /// </summary>
        private void ProcessSubBands(XmlNode bandNode, StiBand band, StiReport report, Color foreColor, Font font)
        {
            foreach (XmlNode node in bandNode.ChildNodes)
            {
                if (node.Name != "SubBands")
                    continue;

                foreach (XmlNode subBandNode in node.ChildNodes)
                {
                    if (subBandNode.Attributes?["ControlType"]?.Value != "SubBand")
                        continue;

                    var childBand = new StiChildBand();
                    childBand.Name = CheckComponentName(subBandNode.Attributes["Name"]?.Value ?? "SubBand");
                    childBand.Height = ToHi(reportUnit, subBandNode.Attributes["HeightF"]?.Value ?? "100");

                    var backColor = subBandNode.Attributes["BackColor"]?.Value;
                    if (!string.IsNullOrEmpty(backColor))
                        childBand.Brush = new StiSolidBrush(ParseStyleColor(backColor));

                    var panel = new StiPanel();
                    foreach (XmlNode controlsNode in subBandNode.ChildNodes)
                    {
                        if (controlsNode.Name == "Controls")
                            ProcessControls(controlsNode, panel, foreColor, report, null, font);
                    }

                    foreach (StiComponent component in panel.Components)
                    {
                        if (component.ClientRectangle.Bottom > childBand.Height)
                            childBand.Height = component.ClientRectangle.Bottom;

                        childBand.Components.Add(component);
                    }

                    SetBandProperties(subBandNode, childBand);
                    ProcessPropertyBindings(subBandNode, childBand);

                    List<StiChildBand> childBands;
                    if (!subBands.TryGetValue(band, out childBands))
                    {
                        childBands = new List<StiChildBand>();
                        subBands[band] = childBands;
                    }

                    childBands.Add(childBand);
                }
            }
        }

        private void AddBand(StiContainer container, StiComponent band)
        {
            container.Components.Add(band);

            List<StiChildBand> childBands;
            if (!subBands.TryGetValue(band, out childBands))
                return;

            foreach (var childBand in childBands)
            {
                container.Components.Add(childBand);
            }
        }

        private void AddBands<T>(StiContainer container, List<T> bands)
            where T : StiComponent
        {
            foreach (var band in bands)
            {
                AddBand(container, band);
            }
        }
        #endregion

        #region Methods.PageInfo
        /// <summary>
        /// The text of a page info: the format of DevExpress gets the number of the page and the count of
        /// the pages, or the current date, as the arguments of string.Format.
        /// </summary>
        private string GetPageInfoText(XmlNode node)
        {
            var format = node.Attributes["TextFormatString"]?.Value ?? node.Attributes["Format"]?.Value;
            var hasFormat = !string.IsNullOrEmpty(format);

            switch (node.Attributes["PageInfo"]?.Value ?? "NumberOfTotal")
            {
                case "NumberOfTotal":
                    return FormatPageInfo(hasFormat ? format : "{0}/{1}", "PageNumber", "TotalPageCount");

                case "Number":
                    return FormatPageInfo(hasFormat ? format : "{0}", "PageNumber");

                case "Total":
                    return FormatPageInfo(hasFormat ? format : "{0}", "TotalPageCount");

                case "RomLowNumber":
                    return FormatPageInfo(hasFormat ? format : "{0}", "ToLowerCase(Roman(PageNumber))");

                case "RomHiNumber":
                    return FormatPageInfo(hasFormat ? format : "{0}", "Roman(PageNumber)");

                case "DateTime":
                    return FormatPageInfo(hasFormat ? format : "{0}", "DateTime.Now");

                default:
                    return FormatPageInfo(format ?? string.Empty);
            }
        }

        private static string FormatPageInfo(string format, params string[] arguments)
        {
            var text = new StringBuilder();
            var position = 0;

            foreach (Match match in formatItemRegex.Matches(format))
            {
                text.Append(format, position, match.Index - position);
                position = match.Index + match.Length;

                var index = int.Parse(match.Groups[1].Value);
                if (index >= arguments.Length)
                    continue;

                var itemFormat = match.Groups[2].Success ? $"{{0:{match.Groups[2].Value}}}" : null;
                text.Append(GetExpressionText(arguments[index], itemFormat));
            }

            return text.Append(format, position, format.Length - position).ToString();
        }
        #endregion
    }
}
