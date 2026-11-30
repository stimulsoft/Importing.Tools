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
using Stimulsoft.Report.BarCodes;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using Stimulsoft.Report.Styles;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Xml;

#if NETCORE
using Font = Stimulsoft.Drawing.Font;
#endif

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The properties of the controls which are not their text: the visibility, the bindings of the colors,
    /// of the images and of the check boxes, the formatting rules, the styles of the odd and even rows.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Fields
        // the reference of a formatting rule -> its node
        private Dictionary<string, XmlNode> formattingRules = new Dictionary<string, XmlNode>();
        // the borders of the report: a control without its own borders takes the borders of its parent
        private StiBorderSides reportBorderSide = StiBorderSides.None;
        #endregion

        #region Methods.Conditions
        private static bool IsFalse(XmlNode node, string attributeName)
        {
            return string.Equals(node.Attributes?[attributeName]?.Value, "false", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// A condition which changes the look of a component and leaves its Enabled property as it is.
        /// </summary>
        private static StiCondition CreateCondition(string expression, StiConditionPermissions permissions)
        {
            var condition = new StiCondition();
            condition.Item = StiFilterItem.Expression;
            condition.Expression = new StiExpression($"{{{expression}}}");
            condition.Permissions = permissions | StiConditionPermissions.Enabled;

            return condition;
        }

        /// <summary>
        /// A condition which shows or hides a component.
        /// </summary>
        private static StiCondition CreateVisibleCondition(string expression, bool visible)
        {
            var condition = new StiCondition();
            condition.Item = StiFilterItem.Expression;
            condition.Expression = new StiExpression($"{{{expression}}}");
            condition.Permissions = StiConditionPermissions.None;
            condition.Enabled = visible;

            return condition;
        }

        /// <summary>
        /// Splits "Iif(a, b, c)" into its arguments. Returns null when the expression is not one call of Iif.
        /// </summary>
        private static List<string> SplitIif(string expression)
        {
            var text = expression.Trim();
            if (text.Length < 5 || !text.StartsWith("iif", StringComparison.OrdinalIgnoreCase) || !text.EndsWith(")"))
                return null;

            var start = text.IndexOf('(');
            if (start < 0 || text.Substring(3, start - 3).Trim().Length > 0)
                return null;

            var arguments = new List<string>();
            var depth = 0;
            var brackets = 0;
            var inString = false;
            var argumentStart = start + 1;

            for (var index = start; index < text.Length; index++)
            {
                var symbol = text[index];

                if (symbol == '\'')
                    inString = !inString;

                if (inString)
                    continue;

                if (symbol == '[')
                    brackets++;

                else if (symbol == ']' && brackets > 0)
                    brackets--;

                if (brackets > 0)
                    continue;

                if (symbol == '(')
                {
                    depth++;
                }
                else if (symbol == ')')
                {
                    depth--;

                    // the call is closed before the end of the text: "Iif(a, b, c) + 1"
                    if (depth == 0 && index < text.Length - 1)
                        return null;
                }
                else if (symbol == ',' && depth == 1)
                {
                    arguments.Add(text.Substring(argumentStart, index - argumentStart).Trim());
                    argumentStart = index + 1;
                }
            }

            if (depth != 0 || inString)
                return null;

            arguments.Add(text.Substring(argumentStart, text.Length - 1 - argumentStart).Trim());
            return arguments;
        }

        /// <summary>
        /// The branches of "Iif(c1, v1, Iif(c2, v2, v3))": the conditions with their values, the last pair has
        /// no condition. Returns null when the expression is not a call of Iif.
        /// </summary>
        private static List<KeyValuePair<string, string>> GetBranches(string expression)
        {
            var arguments = SplitIif(expression);
            if (arguments == null)
                return null;

            var branches = new List<KeyValuePair<string, string>>();

            // "Iif(condition)" is written for a logical value
            if (arguments.Count == 1)
            {
                branches.Add(new KeyValuePair<string, string>(arguments[0], "true"));
                branches.Add(new KeyValuePair<string, string>(null, "false"));
                return branches;
            }

            for (var index = 0; index + 1 < arguments.Count; index += 2)
            {
                branches.Add(new KeyValuePair<string, string>(arguments[index], arguments[index + 1]));
            }

            if (arguments.Count % 2 == 1)
            {
                var rest = arguments[arguments.Count - 1];
                var nestedBranches = GetBranches(rest);

                if (nestedBranches != null)
                    branches.AddRange(nestedBranches);

                else
                    branches.Add(new KeyValuePair<string, string>(null, rest));
            }

            return branches;
        }

        private static string TrimQuotes(string value)
        {
            value = value.Trim();
            return value.Length > 1 && value[0] == '\'' && value[value.Length - 1] == '\''
                ? value.Substring(1, value.Length - 2).Trim()
                : value;
        }

        // A constant of a logical value: true, 'True', 1, '0'.
        private static bool? ParseLogicalConstant(string value)
        {
            switch (TrimQuotes(value).ToLowerInvariant())
            {
                case "true":
                case "1":
                    return true;

                case "false":
                case "0":
                    return false;

                default:
                    return null;
            }
        }

        // A constant of a color: 'Red', '#E57070', Rgb(249, 250, 252).
        private Color? ParseColorConstant(string value)
        {
            value = value.Trim();

            if (value.StartsWith("rgb", StringComparison.OrdinalIgnoreCase) && value.EndsWith(")"))
            {
                var parts = value.Substring(value.IndexOf('(') + 1).TrimEnd(')').Split(',');
                var channels = new List<int>();

                foreach (var part in parts)
                {
                    int channel;
                    if (!int.TryParse(part.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out channel))
                        return null;

                    channels.Add(Math.Max(0, Math.Min(255, channel)));
                }

                return channels.Count == 3 ? Color.FromArgb(channels[0], channels[1], channels[2]) : (Color?)null;
            }

            if (value.Length < 3 || value[0] != '\'' || value[value.Length - 1] != '\'')
                return null;

            var name = TrimQuotes(value);
            if (name.Length == 0 || name.IndexOf('\'') >= 0)
                return null;

            if (string.Equals(name, "Transparent", StringComparison.OrdinalIgnoreCase))
                return Color.Transparent;

            var color = ParseStyleColor(name);
            return color == Color.Transparent ? (Color?)null : color;
        }

        /// <summary>
        /// The condition of a branch which is true only when the branches before it are false.
        /// </summary>
        private static string GetBranchExpression(string condition, List<string> previousConditions)
        {
            if (previousConditions.Count == 0)
                return condition;

            var expression = $"({condition})";
            foreach (var previousCondition in previousConditions)
            {
                expression += $" && !({previousCondition})";
            }

            return expression;
        }

        /// <summary>
        /// A binding of a color or of the bold style: the branches of Iif become the conditions of the component,
        /// the value of the last branch becomes its own value. Returns false when the binding can't be imported.
        /// </summary>
        private bool SetFormatBinding(StiComponent component, string propertyName, string expression)
        {
            var branches = GetBranches(expression);

            // a logical expression without Iif: "[RegionID] == -1"
            if (branches == null && propertyName == "Font.Bold")
            {
                branches = new List<KeyValuePair<string, string>>();
                branches.Add(new KeyValuePair<string, string>(expression, "true"));
            }

            if (branches == null)
                return false;

            component = GetFormatTarget(component);

            var previousConditions = new List<string>();
            var conditions = new List<StiCondition>();
            var font = (component as IStiFont)?.Font;

            foreach (var branch in branches)
            {
                var keepValue = branch.Value.Trim() == "?";
                var color = propertyName == "Font.Bold" ? null : ParseColorConstant(branch.Value);
                var bold = propertyName == "Font.Bold" ? ParseLogicalConstant(branch.Value) : null;

                if (!keepValue && color == null && bold == null)
                    return false;

                if (propertyName == "Font.Bold" && font == null)
                    return false;

                // the last branch has no condition, it is the value of the component itself
                if (branch.Key == null)
                {
                    if (color != null && propertyName == "BackColor" && component is IStiBrush)
                        ((IStiBrush)component).Brush = new StiSolidBrush(color.Value);

                    if (color != null && propertyName == "ForeColor" && component is IStiTextBrush)
                        ((IStiTextBrush)component).TextBrush = new StiSolidBrush(color.Value);

                    if (bold != null)
                        ((IStiFont)component).Font = GetBoldFont(font, bold.Value);

                    continue;
                }

                var translated = TranslateExpression(branch.Key, component.Name);
                if (translated == null)
                    return true;

                var branchExpression = GetBranchExpression(translated, previousConditions);
                previousConditions.Add(translated);

                if (keepValue)
                    continue;

                if (propertyName == "BackColor")
                {
                    var condition = CreateCondition(branchExpression, StiConditionPermissions.BackColor);
                    condition.BackColor = color.Value;
                    conditions.Add(condition);
                }
                else if (propertyName == "ForeColor")
                {
                    var condition = CreateCondition(branchExpression, StiConditionPermissions.TextColor);
                    condition.TextColor = color.Value;
                    conditions.Add(condition);
                }
                else
                {
                    var condition = CreateCondition(branchExpression, StiConditionPermissions.FontStyleBold);
                    condition.Font = GetBoldFont(font, bold.Value);
                    conditions.Add(condition);
                }
            }

            foreach (var condition in conditions)
            {
                component.Conditions.Add(condition);
            }

            return true;
        }

        /// <summary>
        /// The component which shows the colors and the font of a cell: the cell is a panel with one text.
        /// </summary>
        private static StiComponent GetFormatTarget(StiComponent component)
        {
            var panel = component as StiPanel;
            return panel != null && panel.Components.Count == 1 ? panel.Components[0] : component;
        }

        private static Font GetBoldFont(Font font, bool bold)
        {
            var style = bold ? font.Style | FontStyle.Bold : font.Style & ~FontStyle.Bold;
            return new Font(font.FontFamily, font.Size, style);
        }

        /// <summary>
        /// The binding of the visibility: the component is hidden when the expression is false.
        /// </summary>
        private void SetVisibleBinding(StiComponent component, string expression)
        {
            var translated = TranslateExpression(expression, component.Name);
            if (translated == null)
                return;

            // the expression decides, whatever the Visible property of the control says
            component.Enabled = true;
            component.Conditions.Add(CreateVisibleCondition($"!({translated})", false));
        }
        #endregion

        #region Methods.FormattingRules
        private void ProcessFormattingRuleSheet(XmlNode baseNode)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var reference = node.Attributes?["Ref"]?.Value;
                if (!string.IsNullOrEmpty(reference))
                    formattingRules[reference] = node;
            }
        }

        private void ProcessFormattingRuleLinks(XmlNode baseNode, StiComponent component)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var reference = node.Attributes?["Value"]?.Value?.Replace("#Ref-", "");

                XmlNode ruleNode;
                if (string.IsNullOrEmpty(reference) || !formattingRules.TryGetValue(reference, out ruleNode))
                    continue;

                var ruleCondition = ruleNode.Attributes["Condition"]?.Value;
                if (string.IsNullOrWhiteSpace(ruleCondition))
                    continue;

                var translated = TranslateExpression(ruleCondition, component.Name);
                if (translated == null)
                    continue;

                foreach (XmlNode formattingNode in ruleNode.ChildNodes)
                {
                    if (formattingNode.Name == "Formatting")
                        AddRuleConditions(formattingNode, component, translated);
                }
            }
        }

        private void AddRuleConditions(XmlNode formattingNode, StiComponent component, string expression)
        {
            var visible = formattingNode.Attributes["Visible"]?.Value;
            if (!string.IsNullOrEmpty(visible) && !string.Equals(visible, "Default", StringComparison.OrdinalIgnoreCase))
            {
                var isVisible = string.Equals(visible, "True", StringComparison.OrdinalIgnoreCase);
                component.Conditions.Add(CreateVisibleCondition(expression, isVisible));
            }

            var permissions = StiConditionPermissions.None;
            var backColor = formattingNode.Attributes["BackColor"]?.Value;
            var foreColor = formattingNode.Attributes["ForeColor"]?.Value;
            var font = formattingNode.Attributes["Font"]?.Value;

            if (!string.IsNullOrEmpty(backColor))
                permissions |= StiConditionPermissions.BackColor;

            if (!string.IsNullOrEmpty(foreColor))
                permissions |= StiConditionPermissions.TextColor;

            if (!string.IsNullOrEmpty(font))
            {
                permissions |= StiConditionPermissions.Font | StiConditionPermissions.FontSize |
                    StiConditionPermissions.FontStyleBold | StiConditionPermissions.FontStyleItalic |
                    StiConditionPermissions.FontStyleUnderline | StiConditionPermissions.FontStyleStrikeout;
            }

            if (permissions == StiConditionPermissions.None)
                return;

            var condition = CreateCondition(expression, permissions);
            component = GetFormatTarget(component);

            if (!string.IsNullOrEmpty(backColor))
                condition.BackColor = ParseStyleColor(backColor);

            if (!string.IsNullOrEmpty(foreColor))
                condition.TextColor = ParseStyleColor(foreColor);

            if (!string.IsNullOrEmpty(font))
                condition.Font = ParseFont(font);

            component.Conditions.Add(condition);
        }
        #endregion

        #region Methods.Messages
        /// <summary>
        /// Returns the message of the log for a node which the import does not read, or null for a node
        /// which has nothing to import: a reference number, a setting of the designer.
        /// </summary>
        private static string GetNodeMessage(string baseNodeName, string nodeName)
        {
            switch (nodeName.TrimStart('#'))
            {
                case "Ref":
                case "StringFormat":
                case "BorderStyle":
                case "BorderWidthSerializable":
                case "Padding":
                case "StylePriority":
                case "Table":
                case "Tables":
                case "FromAppConfig":
                case "Extensions":
                case "ParameterPanelLayoutItems":
                case "ParameterBindings":
                case "ExportOptions":
                case "DefaultPrinterSettingsUsing":
                    return null;

                case "Scripts":
                    return "The scripts are not imported.";

                case "Watermark":
                case "Watermarks":
                    return "The watermark is not imported.";

                case "CrossBandControls":
                    return "The cross-band lines and boxes are not imported.";

                case "ImageResources":
                    return "The image resources of the report are not imported.";

                default:
                    return $"The node '{baseNodeName}.{nodeName}' is not imported.";
            }
        }
        #endregion

        #region Methods.Styles
        /// <summary>
        /// A style changes only the properties which it defines.
        /// </summary>
        private static void SetStyleFlags(XmlNode node, StiStyle style)
        {
            var hasAlignment = node.Attributes["TextAlignment"] != null;

            style.AllowUseBrush = node.Attributes["BackColor"] != null;
            style.AllowUseTextBrush = node.Attributes["ForeColor"] != null;
            style.AllowUseFont = node.Attributes["Font"] != null;
            style.AllowUseHorAlignment = hasAlignment;
            style.AllowUseVertAlignment = hasAlignment;
            style.AllowUseBorderSides = node.Attributes["Sides"] != null || node.Attributes["Borders"] != null;
            style.AllowUseBorderFormatting = node.Attributes["BorderColor"] != null ||
                node.Attributes["BorderWidth"] != null || node.Attributes["BorderDashStyle"] != null;
        }

        /// <summary>
        /// Applies the style of a control over its own values. The StylePriority node of the control names
        /// the properties which the control keeps in spite of the style.
        /// </summary>
        private void ApplyControlStyle(XmlNode controlNode, StiComponent component, string styleName)
        {
            var style = string.IsNullOrEmpty(styleName) ? null : report.Styles[styleName] as StiStyle;
            if (style == null)
                return;

            var priority = FindChild(controlNode, "StylePriority");
            if (priority != null)
            {
                style = (StiStyle)style.Clone();

                if (IsFalse(priority, "UseFont"))
                    style.AllowUseFont = false;

                if (IsFalse(priority, "UseBackColor"))
                    style.AllowUseBrush = false;

                if (IsFalse(priority, "UseForeColor"))
                    style.AllowUseTextBrush = false;

                if (IsFalse(priority, "UseBorders"))
                    style.AllowUseBorderSides = false;

                if (IsFalse(priority, "UseBorderColor") || IsFalse(priority, "UseBorderWidth") ||
                    IsFalse(priority, "UseBorderDashStyle"))
                    style.AllowUseBorderFormatting = false;

                if (IsFalse(priority, "UseTextAlignment"))
                {
                    style.AllowUseHorAlignment = false;
                    style.AllowUseVertAlignment = false;
                }
            }

            style.SetStyleToComponent(component);
        }
        #endregion

        #region Methods.Controls
        /// <summary>
        /// The styles of the odd and even rows: a data band has such properties, a control gets conditions.
        /// </summary>
        private void SetOddEvenStyles(XmlNode node, StiComponent component)
        {
            var oddStyle = node.Attributes["OddStyleName"]?.Value;
            var evenStyle = node.Attributes["EvenStyleName"]?.Value;
            var hasOddStyle = !string.IsNullOrEmpty(oddStyle) && report.Styles[oddStyle] != null;
            var hasEvenStyle = !string.IsNullOrEmpty(evenStyle) && report.Styles[evenStyle] != null;

            var dataBand = component as StiDataBand;
            if (dataBand != null)
            {
                if (hasOddStyle)
                    dataBand.OddStyle = oddStyle;

                if (hasEvenStyle)
                    dataBand.EvenStyle = evenStyle;

                return;
            }

            if (component is StiBand)
                return;

            if (hasOddStyle)
            {
                var condition = CreateCondition("(Line % 2) == 1", StiConditionPermissions.All);
                condition.Style = oddStyle;
                component.Conditions.Add(condition);
            }

            if (hasEvenStyle)
            {
                var condition = CreateCondition("(Line % 2) == 0", StiConditionPermissions.All);
                condition.Style = evenStyle;
                component.Conditions.Add(condition);
            }
        }

        /// <summary>
        /// The visibility, the bindings and the formatting rules of a row of a table go to its cells.
        /// </summary>
        private void SetRowProperties(XmlNode rowNode, List<StiPanel> cells)
        {
            foreach (var cell in cells)
            {
                if (IsFalse(rowNode, "Visible"))
                    cell.Enabled = false;

                ProcessPropertyBindings(rowNode, cell);
            }
        }

        /// <summary>
        /// The cells of a row have one height: when the text of a cell grows, the other cells grow with it.
        /// It is set for a table of one row, where the height of the table is the height of the row.
        /// </summary>
        private static void SetRowGrowing(StiPanel tablePanel)
        {
            foreach (StiComponent cell in tablePanel.Components)
            {
                cell.GrowToHeight = true;

                var cellPanel = cell as StiPanel;
                if (cellPanel != null && cellPanel.Components.Count == 1)
                    cellPanel.Components[0].GrowToHeight = true;
            }
        }

        private static bool HasRowSpan(XmlNode tableNode)
        {
            foreach (XmlNode node in tableNode.SelectNodes(".//*[@RowSpan]"))
            {
                int rowSpan;
                if (int.TryParse(node.Attributes["RowSpan"].Value, out rowSpan) && rowSpan > 1)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Puts the cells of every row of a table into a panel of the row: the cells of a row grow together,
        /// and a row which grows moves the rows below it.
        /// </summary>
        private void SetTableRows(StiPanel tablePanel, StiComponent[,] cells)
        {
            for (var rowIndex = 0; rowIndex < cells.GetLength(0); rowIndex++)
            {
                var rowCells = new List<StiComponent>();
                var top = double.MaxValue;
                var bottom = double.MinValue;
                var isEnabled = false;

                for (var columnIndex = 0; columnIndex < cells.GetLength(1); columnIndex++)
                {
                    var cell = cells[rowIndex, columnIndex];
                    if (cell == null || !tablePanel.Components.Contains(cell))
                        continue;

                    rowCells.Add(cell);
                    top = Math.Min(top, cell.Top);
                    bottom = Math.Max(bottom, cell.Bottom);
                    isEnabled |= cell.Enabled;
                }

                if (rowCells.Count == 0)
                    continue;

                var rowPanel = new StiPanel();
                rowPanel.Name = CheckComponentName($"{tablePanel.Name}Row{rowIndex + 1}");
                rowPanel.CanGrow = true;
                rowPanel.CanShrink = false;
                rowPanel.Enabled = isEnabled;
                rowPanel.ClientRectangle = new RectangleD(0, top, tablePanel.Width, bottom - top);

                foreach (var cell in rowCells)
                {
                    tablePanel.Components.Remove(cell);
                    cell.Top -= top;
                    rowPanel.Components.Add(cell);
                }

                SetRowGrowing(rowPanel);
                tablePanel.Components.Add(rowPanel);
            }
        }

        private static StiCheckBox FindCheckBox(StiComponent component)
        {
            var checkBox = component as StiCheckBox;
            var container = component as StiContainer;

            if (checkBox != null || container == null)
                return checkBox;

            foreach (StiComponent child in container.Components)
            {
                if (child is StiCheckBox)
                    return (StiCheckBox)child;
            }

            return null;
        }

        /// <summary>
        /// Sets a property of a component to an expression. Returns false when the component has no such
        /// property or the binding is not imported.
        /// </summary>
        private bool SetPropertyBinding(StiComponent component, string propertyName, string expression)
        {
            var image = component as StiImage;
            var checkBox = FindCheckBox(component);

            switch (propertyName)
            {
                case "Visible":
                    SetVisibleBinding(component, expression);
                    return true;

                case "BackColor":
                case "ForeColor":
                case "Font.Bold":
                    return SetFormatBinding(component, propertyName, expression);

                case "Bookmark":
                case "NavigateUrl":
                case "CheckBoxState":
                case "CheckState":
                case "ImageUrl":
                case "ImageSource":
                    break;

                default:
                    return false;
            }

            if ((propertyName.StartsWith("Check", StringComparison.Ordinal) && checkBox == null) ||
                (propertyName.StartsWith("Image", StringComparison.Ordinal) && image == null))
                return false;

            var translated = TranslateExpression(expression, component.Name);
            if (translated == null)
                return true;

            var text = $"{{{translated}}}";

            switch (propertyName)
            {
                case "Bookmark":
                    component.Bookmark = new StiBookmarkExpression(text);
                    break;

                case "NavigateUrl":
                    component.Hyperlink = new StiHyperlinkExpression(text);
                    break;

                case "ImageUrl":
                    image.ImageURL = new StiImageURLExpression(text);
                    break;

                case "ImageSource":
                    image.ImageData = new StiImageDataExpression(text);
                    break;

                default:
                    checkBox.Checked = new StiCheckedExpression(text);
                    break;
            }

            return true;
        }

        // The text of a bar code is its code.
        private void SetBarCodeBinding(StiBarCode barCode, string expression)
        {
            if (barCode == null)
                return;

            var translated = TranslateExpression(expression, barCode.Name);
            if (translated != null)
                barCode.Code = new StiBarCodeExpression($"{{{translated}}}");
        }

        /// <summary>
        /// The bindings of a control or of a band, except the binding of the text, and its formatting rules.
        /// </summary>
        private void ProcessPropertyBindings(XmlNode controlNode, StiComponent component)
        {
            foreach (XmlNode node in controlNode.ChildNodes)
            {
                if (node.Name == "FormattingRuleLinks")
                {
                    ProcessFormattingRuleLinks(node, component);
                    continue;
                }

                if (node.Name != "ExpressionBindings" && node.Name != "DataBindings")
                    continue;

                foreach (XmlNode bindingNode in node.ChildNodes)
                {
                    var propertyName = bindingNode.Attributes?["PropertyName"]?.Value;
                    var expression = bindingNode.Attributes?["Expression"]?.Value;

                    // a binding of the old format names the member of the data source
                    if (node.Name == "DataBindings")
                    {
                        var member = bindingNode.Attributes?["DataMember"]?.Value;
                        expression = string.IsNullOrEmpty(member) ? null : $"[{member}]";

                        if (propertyName == "Image")
                            propertyName = "ImageSource";
                    }

                    if (string.IsNullOrEmpty(propertyName) || IsBlankExpression(expression))
                        continue;

                    if (propertyName == "Text")
                    {
                        SetBarCodeBinding(component as StiBarCode, expression);
                        continue;
                    }

                    if (!SetPropertyBinding(component, propertyName, expression))
                    {
                        errorList.Add($"The binding of '{propertyName}' of '{component.Name}' is not imported: " +
                            expression.Trim());
                    }
                }
            }
        }

        /// <summary>
        /// The properties of a control which every component has: the visibility, the bookmark, the link,
        /// the styles of the odd and even rows, the bindings and the formatting rules.
        /// </summary>
        private void SetControlProperties(XmlNode node, StiComponent component)
        {
            if (IsFalse(node, "Visible"))
                component.Enabled = false;

            var bookmark = node.Attributes["Bookmark"]?.Value;
            if (!string.IsNullOrEmpty(bookmark))
                component.Bookmark = new StiBookmarkExpression(bookmark);

            var navigateUrl = node.Attributes["NavigateUrl"]?.Value;
            if (!string.IsNullOrEmpty(navigateUrl))
                component.Hyperlink = new StiHyperlinkExpression(navigateUrl);

            var text = component as StiText;
            if (text != null)
                SetTextProperties(node, text);

            var image = component as StiImage;
            if (image != null)
                SetImageProperties(node, image);

            SetOddEvenStyles(node, component);
            ProcessPropertyBindings(node, component);
        }

        /// <summary>
        /// The sizing of a picture which keeps it inside of its bounds, and the alignment of the picture.
        /// </summary>
        private static void SetImageProperties(XmlNode node, StiImage image)
        {
            var sizing = node.Attributes["Sizing"]?.Value;
            var alignment = node.Attributes["ImageAlignment"]?.Value ?? string.Empty;

            if (sizing == "Squeeze")
            {
                // a picture which is larger than its bounds is made smaller, the proportions are kept
                image.CanGrow = false;
                image.Stretch = true;
                image.AspectRatio = true;
                image.HorAlignment = StiHorAlignment.Center;
                image.VertAlignment = StiVertAlignment.Center;
            }
            else if (sizing == "Cover")
            {
                image.CanGrow = false;
                image.Stretch = true;
            }
            else if (sizing == "CenterImage")
            {
                image.CanGrow = false;
                image.HorAlignment = StiHorAlignment.Center;
                image.VertAlignment = StiVertAlignment.Center;
            }

            if (alignment.EndsWith("Left", StringComparison.Ordinal))
                image.HorAlignment = StiHorAlignment.Left;

            else if (alignment.EndsWith("Center", StringComparison.Ordinal))
                image.HorAlignment = StiHorAlignment.Center;

            else if (alignment.EndsWith("Right", StringComparison.Ordinal))
                image.HorAlignment = StiHorAlignment.Right;

            if (alignment.StartsWith("Top", StringComparison.Ordinal))
                image.VertAlignment = StiVertAlignment.Top;

            else if (alignment.StartsWith("Middle", StringComparison.Ordinal))
                image.VertAlignment = StiVertAlignment.Center;

            else if (alignment.StartsWith("Bottom", StringComparison.Ordinal))
                image.VertAlignment = StiVertAlignment.Bottom;
        }

        private static void SetTextProperties(XmlNode node, StiText text)
        {
            if (IsFalse(node, "CanGrow"))
                text.CanGrow = false;

            if (IsTrue(node, "CanShrink"))
                text.CanShrink = true;

            var wordWrap = node.Attributes["WordWrap"]?.Value;
            if (IsFalse(node, "WordWrap") || wordWrap == "NoWrap")
                text.WordWrap = false;

            // One word of a text which can't grow has no place to wrap at: with the wrapping a word which is
            // a little wider than its bounds is broken in the middle and loses its end.
            var value = text.Text?.Value ?? string.Empty;
            var words = value.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);

            if (IsFalse(node, "CanGrow") && words.Length == 1 && value.IndexOf('{') < 0)
                text.WordWrap = false;

            float angle;
            if (float.TryParse(node.Attributes["Angle"]?.Value, NumberStyles.Float, CultureInfo.InvariantCulture,
                out angle))
                text.Angle = angle;

            switch (node.Attributes["ProcessDuplicatesMode"]?.Value)
            {
                case "Merge":
                    text.ProcessingDuplicates = StiProcessingDuplicatesType.Merge;
                    break;

                case "Suppress":
                case "SuppressAndShrink":
                    text.ProcessingDuplicates = StiProcessingDuplicatesType.Hide;
                    break;
            }
        }

        /// <summary>
        /// The value of a parameter can be an expression: "Today()".
        /// </summary>
        private void SetParameterExpression(XmlNode parameterNode, StiVariable variable)
        {
            foreach (XmlNode node in parameterNode.ChildNodes)
            {
                if (node.Name != "ExpressionBindings")
                    continue;

                foreach (XmlNode bindingNode in node.ChildNodes)
                {
                    var propertyName = bindingNode.Attributes?["PropertyName"]?.Value;
                    var expression = bindingNode.Attributes?["Expression"]?.Value;

                    if (propertyName != "Value" || string.IsNullOrWhiteSpace(expression))
                        continue;

                    var translated = TranslateExpression(expression, variable.Name);
                    if (translated == null)
                        continue;

                    variable.InitBy = StiVariableInitBy.Expression;
                    variable.Value = translated;
                }
            }
        }
        #endregion
    }
}
