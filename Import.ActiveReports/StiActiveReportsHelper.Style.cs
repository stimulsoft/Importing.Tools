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
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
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
            foreach (var styleName in styleSheet.Keys.Where(name => !report.Styles.Contains(name)))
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

            ApplyStyleBorders(properties, component);

            if (className != null && string.IsNullOrWhiteSpace(inline) && styleSheet.ContainsKey(className))
                component.ComponentStyle = className;
        }

        /// <summary>
        /// The sides of the border written in the style: border-bottom-style: solid; border-bottom-width: 3px;
        /// border-bottom-color: red. A side without the style is not drawn.
        /// </summary>
        private static void ApplyStyleBorders(Dictionary<string, string> properties, StiComponent component)
        {
            var border = component as IStiBorder;
            if (border == null)
                return;

            StiAdvancedBorder advanced = null;

            foreach (var side in new[] { "top", "right", "bottom", "left" })
            {
                string cssStyle;
                if (!properties.TryGetValue("border-" + side + "-style", out cssStyle))
                    continue;

                var penStyle = ParseCssBorderStyle(cssStyle);
                if (penStyle == StiPenStyle.None)
                    continue;

                if (advanced == null)
                    advanced = border.Border as StiAdvancedBorder ?? new StiAdvancedBorder();

                var borderSide = side == "top" ? advanced.TopSide
                    : side == "right" ? advanced.RightSide
                    : side == "bottom" ? advanced.BottomSide
                    : advanced.LeftSide;

                borderSide.Style = penStyle;

                string width;
                double size;
                if (properties.TryGetValue("border-" + side + "-width", out width) &&
                    double.TryParse(Regex.Match(width, @"[\d.]+").Value, NumberStyles.Float,
                        CultureInfo.InvariantCulture, out size) && size > 0)
                {
                    borderSide.Size = size;
                }

                string color;
                if (properties.TryGetValue("border-" + side + "-color", out color))
                    borderSide.Color = ParseStyleColor(color);
            }

            if (advanced != null)
                border.Border = advanced;
        }

        private static StiPenStyle ParseCssBorderStyle(string value)
        {
            switch (value.Trim().ToLowerInvariant())
            {
                case "none":
                case "hidden":
                    return StiPenStyle.None;

                case "dashed":
                    return StiPenStyle.Dash;

                case "dotted":
                    return StiPenStyle.Dot;

                case "double":
                    return StiPenStyle.Double;

                default:
                    return StiPenStyle.Solid;
            }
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
                            // The sides of the border are applied to the component, see ApplyStyleBorders.
                            if (!attributeName.StartsWith("border-"))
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

                        //other threads must not see a partly filled table
                        var nameToColor = new Hashtable();
                        for (int index = 0; index < initData.GetLength(0); index++)
                        {
                            string key = initData[index, 0].ToLowerInvariant();
                            int colorInt = Convert.ToInt32(initData[index, 1].Substring(1), 16);
                            Color value = Color.FromArgb(0xFF, (colorInt >> 16) & 0xFF, (colorInt >> 8) & 0xFF, colorInt & 0xFF);
                            nameToColor[key] = value;
                        }

                        HtmlNameToColor = nameToColor;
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
    }
}
