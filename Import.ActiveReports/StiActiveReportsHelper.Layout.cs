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
using System.Linq;
using System.Xml;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region AR.PageBreak
        /// <summary>
        /// A break of the page inside a section: the controls below the break go to a child band that starts
        /// a new page, see ProcessPageBreaks.
        /// </summary>
        private StiComponent ProcessARPageBreak(XmlNode baseNode, StiBand band)
        {
            var top = baseNode.Attributes["Top"]?.Value;
            var position = string.IsNullOrEmpty(top) ? 0 : ToHi(top);

            List<double> breaks;
            if (!pageBreaks.TryGetValue(band, out breaks))
            {
                breaks = new List<double>();
                pageBreaks[band] = breaks;
            }

            breaks.Add(position);
            return null;
        }

        private void ProcessPageBreaks(StiReport report, StiPage page)
        {
            foreach (var item in pageBreaks)
            {
                var band = item.Key;
                var breaks = item.Value.Distinct().OrderBy(position => position).ToList();
                var index = page.Components.IndexOf(band);

                if (breaks[0] <= 0 && band is StiDynamicBand)
                {
                    ((StiDynamicBand)band).NewPageBefore = true;
                    breaks.RemoveAt(0);
                }

                for (var pos = 0; pos < breaks.Count; pos++)
                {
                    var start = breaks[pos];
                    var end = pos + 1 < breaks.Count ? breaks[pos + 1] : double.MaxValue;
                    if (start >= band.Height)
                        break;

                    var childBand = new StiChildBand();
                    childBand.Name = StiNameCreation.CreateName(report, band.Name + "Break");
                    childBand.NewPageBefore = true;
                    childBand.CanBreak = band.CanBreak;
                    childBand.Height = Math.Min(end, band.Height) - start;
                    childBand.Page = page;
                    childBand.Parent = page;
                    childBand.Brush = band.Brush;

                    foreach (var component in band.Components.Cast<StiComponent>().ToList())
                    {
                        if (component.Top < start || component.Top >= end)
                            continue;

                        band.Components.Remove(component);
                        component.Top -= start;
                        component.Parent = childBand;
                        childBand.Components.Add(component);
                    }

                    page.Components.Insert(++index, childBand);
                }

                if (breaks.Count > 0 && breaks[0] < band.Height)
                    band.Height = breaks[0];
            }
        }
        #endregion

        #region AR.CrossSection
        /// <summary>
        /// A line or a box that starts in a header and ends in its footer: a cross primitive of the page
        /// with the start point in the header and the end point in the footer, see ProcessCrossSections.
        /// </summary>
        private StiComponent ProcessARCrossSection(XmlNode baseNode, StiReport report, StiPage page, StiBand band,
            bool isBox)
        {
            StiCrossLinePrimitive component;
            if (isBox)
                component = new StiRectanglePrimitive();

            else
                component = new StiVerticalLinePrimitive();

            component.Color = Color.Black;
            component.Size = 1;

            double right = 0;
            double bottom = 0;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        component.Name = node.Value;
                        break;

                    case "Left":
                        component.Left = ToHi(node.Value);
                        break;

                    case "Top":
                        component.Top = ToHi(node.Value);
                        break;

                    case "Right":
                        right = ToHi(node.Value);
                        break;

                    case "Bottom":
                        bottom = ToHi(node.Value);
                        break;

                    case "LineColor":
                        component.Color = ParseColor(node);
                        break;

                    case "LineStyle":
                        component.Style = ParseLineStyle(node.Value);
                        break;

                    case "LineWeight":
                        component.Size = (float)ParseDouble(node.Value);
                        break;

                    case "Visible":
                        if (node.Value == "0")
                            component.Enabled = false;
                        break;

                    case "BackColor":
                    case "Type":
                        break;

                    default:
                        ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            if (isBox)
                component.Width = Math.Max(0, right - component.Left);

            component.Name = component.Name ?? StiNameCreation.CreateName(report, isBox ? "Box" : "Line");
            crossSections.Add(Tuple.Create(component, band, bottom));
            return null;
        }

        /// <summary>
        /// Places the cross primitives: a header of a group ends in the footer of the group, the header of
        /// the page in the footer of the page, the header of the report in the footer of the report.
        /// </summary>
        private void ProcessCrossSections(StiReport report, StiPage page)
        {
            var groupHeaders = sectionBands.OfType<StiGroupHeaderBand>().ToList();
            var groupFooters = sectionBands.OfType<StiGroupFooterBand>().ToList();

            foreach (var crossSection in crossSections)
            {
                var component = crossSection.Item1;
                var startBand = crossSection.Item2;
                StiBand endBand = null;

                if (startBand is StiGroupHeaderBand)
                {
                    var index = groupHeaders.IndexOf((StiGroupHeaderBand)startBand);
                    var footerIndex = groupFooters.Count - 1 - index;
                    if (footerIndex >= 0 && footerIndex < groupFooters.Count)
                        endBand = groupFooters[footerIndex];
                }
                else if (startBand is StiPageHeaderBand)
                {
                    endBand = sectionBands.OfType<StiPageFooterBand>().FirstOrDefault();
                }
                else if (startBand is StiReportTitleBand)
                {
                    endBand = sectionBands.OfType<StiReportSummaryBand>().FirstOrDefault();
                }

                var bottom = crossSection.Item3;
                if (endBand == null)
                {
                    endBand = startBand;
                    bottom = startBand.Height;
                }

                var start = new StiStartPointPrimitive();
                start.Name = StiNameCreation.CreateName(report, "StartPoint");
                start.Left = component.Left;
                start.Top = component.Top;
                start.ReferenceToGuid = component.Guid;
                start.Parent = startBand;
                start.Page = page;
                startBand.Components.Add(start);

                var end = new StiEndPointPrimitive();
                end.Name = StiNameCreation.CreateName(report, "EndPoint");
                end.Left = component.Left + component.Width;
                end.Top = bottom;
                end.ReferenceToGuid = component.Guid;
                end.Parent = endBand;
                end.Page = page;
                endBand.Components.Add(end);

                component.Top += startBand.Top;
                component.Parent = page;
                component.Page = page;
                component.Report = report;
                page.Components.Add(component);
            }
        }
        #endregion
    }
}
