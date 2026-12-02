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
using System.Text;
using System.Text.RegularExpressions;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region Script
        /// <summary>
        /// The script of ActiveReports is the code of C# or VB.NET written for the objects of ActiveReports:
        /// rpt.Fields, the sections and their controls, TextBox.Value. The engine does not run it, so the code
        /// is kept in the code of the report as a comment, and the usual parts of it are converted to the
        /// properties of the report: the calculated fields of FetchData, the values of the controls counted
        /// from other controls and the colors of the alternating rows.
        /// </summary>
        private void ConvertScript(StiReport report, string language)
        {
            if (string.IsNullOrWhiteSpace(scriptText))
                return;

            var isVb = language != null && language.StartsWith("VB", StringComparison.OrdinalIgnoreCase);
            var code = RemoveScriptComments(scriptText, isVb);
            var handlers = GetScriptHandlers(code, isVb);
            var colors = GetScriptColors(code, isVb);
            var converted = new List<string>();

            ConvertScriptCalcFields(code, handlers, isVb, converted);
            ConvertScriptValues(handlers, isVb, report, converted);
            ConvertScriptRowColors(handlers, colors, report, converted);

            KeepScript(report, language);

            var message = $"The script of {layoutName} ({language}) is not run by the engine, it is kept as " +
                "a comment in the code of the report.";

            if (converted.Count > 0)
                message += " Converted to the properties of the report: " + string.Join(", ", converted.Distinct()) + ".";

            ThrowError(null, null, message);
        }

        /// <summary>
        /// Puts the script at the top of the code of the report, every line as a comment.
        /// </summary>
        private void KeepScript(StiReport report, string language)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"// The script of {layoutName} in ActiveReports ({language}), kept by the import.");
            sb.AppendLine("// The engine does not run it: move what is needed to the events of the components.");

            foreach (var line in scriptText.Replace("\r\n", "\n").Split('\n'))
            {
                sb.AppendLine("// " + line);
            }

            sb.AppendLine();
            report.Script = sb + report.Script;
        }

        /// <summary>
        /// Removes the comments of the code, the strings are kept: VB starts a comment with an apostrophe.
        /// </summary>
        private static string RemoveScriptComments(string code, bool isVb)
        {
            var sb = new StringBuilder();
            var pos = 0;

            while (pos < code.Length)
            {
                var ch = code[pos];

                if (ch == '"')
                {
                    var end = code.IndexOf('"', pos + 1);
                    end = end < 0 ? code.Length - 1 : end;
                    sb.Append(code, pos, end - pos + 1);
                    pos = end + 1;
                    continue;
                }

                var isLineComment = isVb
                    ? ch == '\''
                    : ch == '/' && pos + 1 < code.Length && code[pos + 1] == '/';

                if (isLineComment)
                {
                    while (pos < code.Length && code[pos] != '\n')
                    {
                        pos++;
                    }
                    continue;
                }

                if (!isVb && ch == '/' && pos + 1 < code.Length && code[pos + 1] == '*')
                {
                    var end = code.IndexOf("*/", pos + 2, StringComparison.Ordinal);
                    pos = end < 0 ? code.Length : end + 2;
                    continue;
                }

                sb.Append(ch);
                pos++;
            }

            return sb.ToString();
        }

        /// <summary>
        /// The bodies of the handlers by their names: Detail_Format, ActiveReport_FetchData.
        /// </summary>
        private static Dictionary<string, string> GetScriptHandlers(string code, bool isVb)
        {
            var handlers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            if (isVb)
            {
                foreach (Match match in vbHandlerRegex.Matches(code))
                {
                    handlers[match.Groups["name"].Value] = match.Groups["body"].Value;
                }

                return handlers;
            }

            foreach (Match match in csHandlerRegex.Matches(code))
            {
                var start = match.Index + match.Length;
                var end = FindClosingBrace(code, start);
                if (end > start)
                    handlers[match.Groups["name"].Value] = code.Substring(start, end - start);
            }

            return handlers;
        }

        private static int FindClosingBrace(string code, int start)
        {
            var depth = 1;

            for (var pos = start; pos < code.Length; pos++)
            {
                if (code[pos] == '"')
                {
                    var end = code.IndexOf('"', pos + 1);
                    if (end < 0)
                        return -1;

                    pos = end;
                }
                else if (code[pos] == '{')
                {
                    depth++;
                }
                else if (code[pos] == '}' && --depth == 0)
                {
                    return pos;
                }
            }

            return -1;
        }

        /// <summary>
        /// The member variables of the type Color with their values: private Color rowColor = Color.White;
        /// </summary>
        private static Dictionary<string, string> GetScriptColors(string code, bool isVb)
        {
            var colors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var regex = isVb ? vbColorMemberRegex : csColorMemberRegex;

            foreach (Match match in regex.Matches(code))
            {
                colors[match.Groups["name"].Value] = match.Groups["value"].Value.Trim();
            }

            return colors;
        }

        /// <summary>
        /// The local variables of a handler with their values: double freight = Convert.ToDouble(x.Value);
        /// </summary>
        private static Dictionary<string, string> GetScriptLocals(string body, bool isVb)
        {
            var locals = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var regex = isVb ? vbLocalRegex : csLocalRegex;

            foreach (Match match in regex.Matches(body))
            {
                locals[match.Groups["name"].Value] = match.Groups["value"].Value.Trim();
            }

            return locals;
        }

        private static bool HasScriptBranches(string body)
        {
            return Regex.IsMatch(body, @"\b(if|If|for|For|foreach|while|While|switch|Select|Do)\b");
        }

        /// <summary>
        /// A field added in DataInitialize and set in FetchData from the other fields is a calculated field:
        /// rpt.Fields["ExtendedPrice"].Value = quantity * unitPrice;
        /// </summary>
        private void ConvertScriptCalcFields(string code, Dictionary<string, string> handlers, bool isVb,
            List<string> converted)
        {
            var addedFields = new HashSet<string>(
                Regex.Matches(code, @"Fields\.Add\s*\(\s*""(?<name>\w+)""").Cast<Match>()
                    .Select(match => match.Groups["name"].Value),
                StringComparer.OrdinalIgnoreCase);

            var body = handlers.FirstOrDefault(handler => handler.Key.EndsWith("_FetchData")).Value;
            if (addedFields.Count == 0 || body == null || HasScriptBranches(body))
                return;

            var locals = GetScriptLocals(body, isVb);
            var regex = isVb ? vbFieldAssignRegex : csFieldAssignRegex;

            foreach (Match match in regex.Matches(body))
            {
                var name = match.Groups["name"].Value;
                if (!addedFields.Contains(name) || calcFields.ContainsKey(name))
                    continue;

                var formula = ConvertScriptExpression(match.Groups["value"].Value, locals, isFormula: true);
                if (formula == null)
                    continue;

                calcFields[name] = formula;
                GetFieldName(name);
                converted.Add("the calculated field " + name);
            }
        }

        /// <summary>
        /// A value of a control counted from the values of other controls in an event of a section:
        /// txtTotal.Value = Convert.ToDouble(txtFreight.Value) + Convert.ToDouble(txtSubTotal.Value).
        /// The text gets the expression with the expressions of the other texts.
        /// </summary>
        private void ConvertScriptValues(Dictionary<string, string> handlers, bool isVb, StiReport report,
            List<string> converted)
        {
            foreach (var handler in handlers)
            {
                // The start of the report sets the date of today to the texts, the rest of it is not converted.
                var isReportStart = handler.Key.EndsWith("_ReportStart");
                var isSectionEvent = handler.Key.EndsWith("_Format") || handler.Key.EndsWith("_BeforePrint");

                if (!isReportStart && !isSectionEvent)
                    continue;

                if (isSectionEvent && (handler.Key.StartsWith("ActiveReport_") || HasScriptBranches(handler.Value)))
                    continue;

                var locals = GetScriptLocals(handler.Value, isVb);
                var statements = isVb
                    ? handler.Value.Split('\n')
                    : handler.Value.Split(';');

                foreach (var statement in statements)
                {
                    var match = controlAssignRegex.Match(statement.Trim());
                    if (!match.Success)
                        continue;

                    if (isReportStart && !Regex.IsMatch(match.Groups["value"].Value.Trim().TrimEnd(';'),
                        @"^DateTime\.(Today|Now)(\.\w+)?$"))
                        continue;

                    var targetName = GetScriptControlName(match.Groups["target"].Value);
                    var target = FindControl(targetName) as StiText;
                    if (target == null)
                        continue;

                    var expression = ConvertScriptExpression(match.Groups["value"].Value, locals, isFormula: false,
                        report: report);

                    if (expression == null)
                        continue;

                    target.Text = "{" + expression + "}";

                    if (expression.Contains(DataBandPlaceholder) && !summaryTexts.Contains(target))
                        summaryTexts.Add(target);

                    converted.Add("the value of " + target.Name);
                }
            }
        }

        /// <summary>
        /// The name of the control on the left of an assignment: txtTotal, Me.txtTotal or
        /// ((TextBox)rpt.Sections["GF"].Controls["txtTotal"]).
        /// </summary>
        private static string GetScriptControlName(string target)
        {
            var match = Regex.Match(target, @"Controls\s*[\[\(]\s*""(?<name>\w+)""");
            if (match.Success)
                return match.Groups["name"].Value;

            return Regex.Replace(target, @"^(this|Me)\.", string.Empty).Trim();
        }

        /// <summary>
        /// Converts an expression of the script: the fields and the controls are replaced, the conversions to
        /// a number are removed, the result must have only them, the numbers, the strings, Format and the
        /// operators. Returns null for any other code. A formula of a calculated field has the names of
        /// the fields, an expression of a text has the expressions of the report.
        /// </summary>
        private string ConvertScriptExpression(string expression, Dictionary<string, string> locals,
            bool isFormula, StiReport report = null)
        {
            var text = expression.Trim().TrimEnd(';').Trim();

            // The local variables are the expressions they are set to, a variable can use another one.
            for (var pass = 0; pass < 5; pass++)
            {
                var changed = false;

                foreach (var local in locals)
                {
                    var replaced = Regex.Replace(text, @"(?<![\w.""])" + Regex.Escape(local.Key) + @"\b",
                        "(" + local.Value.TrimEnd(';').Trim() + ")");

                    if (replaced != text)
                    {
                        text = replaced;
                        changed = true;
                    }
                }

                if (!changed)
                    break;
            }

            var tokens = new List<string>();

            // A formula reads the fields by their names: a name with other symbols is not a name there.
            if (isFormula && fieldRefRegex.Matches(text).Cast<Match>()
                .Any(match => !Regex.IsMatch(match.Groups["name"].Value, @"^[A-Za-z_]\w*$")))
                return null;

            text = fieldRefRegex.Replace(text, match =>
            {
                var name = match.Groups["name"].Value;
                tokens.Add(isFormula ? name : dataSourceName + "." + GetFieldName(name));
                return "@" + (tokens.Count - 1) + "@";
            });

            if (!isFormula)
            {
                text = controlRefRegex.Replace(text, match =>
                {
                    var name = match.Groups["sectioned"].Success
                        ? match.Groups["sectioned"].Value
                        : match.Groups["name"].Value;

                    var control = FindControl(name) as StiText;
                    var value = control != null ? GetTextExpression(control) : null;
                    if (value == null)
                        return match.Value;

                    tokens.Add("(" + value + ")");
                    return "@" + (tokens.Count - 1) + "@";
                });
            }

            // The conversions to a number and the culture of the conversion do nothing in the interpretation.
            text = Regex.Replace(text, @",\s*(System\.Globalization\.)?CultureInfo\.\w+", string.Empty);
            text = Regex.Replace(text, @",\s*(System\.)?(Double|Decimal|Single)\s*\)", ")");
            text = Regex.Replace(text, @"\b(Convert\.To(Double|Decimal|Single)|CDbl|CDec|CType|DirectCast)\s*\(", "(");
            text = Regex.Replace(text, @"\(\s*(System\.)?(double|decimal|float|Double|Decimal|Single)\s*\)",
                string.Empty);
            text = Regex.Replace(text, @"(\[String\]|String|string)\.Format\s*\(", "Format(");

            // The conversion to an integer drops the fraction in C#, the cast of the interpretation rounds.
            text = Regex.Replace(text, @"\b(int|Int32|long|Int64)\.Parse\s*\(\s*(?<value>@\d+@)\s*\.ToString\(\)\s*\)",
                "Math.Truncate(${value})");
            text = ConvertIntegerCasts(text);

            var rest = Regex.Replace(text,
                @"@\d+@|""[^""]*""|\b\d+(\.\d+)?\b|\bFormat\(|\bMath\.Truncate\(|\bDateTime\.(Today|Now)(\.\w+)?", " ");
            if (Regex.IsMatch(rest, @"[^\s+\-*/(),]"))
                return null;

            // An expression without fields and controls is a value of the code, the date of today as a rule.
            if (tokens.Count == 0 && !text.Contains("DateTime."))
                return null;

            return Regex.Replace(text, @"@(?<index>\d+)@", match => tokens[int.Parse(match.Groups["index"].Value)]);
        }

        /// <summary>
        /// Replaces a cast to an integer by Math.Truncate of its operand: a token or an expression in brackets,
        /// (int) ((double)x * 0.05) gives Math.Truncate((x * 0.05)).
        /// </summary>
        private static string ConvertIntegerCasts(string text)
        {
            var castRegex = new Regex(@"\(\s*(int|Int32|long|Int64)\s*\)\s*");

            while (true)
            {
                var match = castRegex.Match(text);
                if (!match.Success)
                    return text;

                var start = match.Index + match.Length;
                int end;

                var token = Regex.Match(text.Substring(start), @"^@\d+@");
                if (token.Success)
                {
                    end = start + token.Length;
                }
                else if (start < text.Length && text[start] == '(')
                {
                    end = FindClosingBracket(text, start) + 1;
                    if (end <= start)
                        return text;
                }
                else
                {
                    return text;
                }

                text = text.Substring(0, match.Index) + "Math.Truncate(" + text.Substring(start, end - start) + ")" +
                    text.Substring(end);
            }
        }

        private static int FindClosingBracket(string text, int start)
        {
            var depth = 0;

            for (var pos = start; pos < text.Length; pos++)
            {
                if (text[pos] == '(')
                    depth++;

                else if (text[pos] == ')' && --depth == 0)
                    return pos;
            }

            return -1;
        }

        /// <summary>
        /// The expression of a text that shows one expression, {ds.Freight}; null for a text with words.
        /// </summary>
        private static string GetTextExpression(StiText text)
        {
            var value = text.Text?.Value?.Trim() ?? string.Empty;
            if (value.Length < 3 || value[0] != '{' || value[value.Length - 1] != '}')
                return null;

            var inner = value.Substring(1, value.Length - 2);
            return inner.Contains("{") || inner.Contains("}") ? null : inner;
        }

        /// <summary>
        /// The colors of the alternating rows: an event of the details sets one of two colors to the section
        /// by a counter divided by 2. The band gets the styles of the odd and of the even rows.
        /// </summary>
        private void ConvertScriptRowColors(Dictionary<string, string> handlers, Dictionary<string, string> colors,
            StiReport report, List<string> converted)
        {
            foreach (var handler in handlers)
            {
                var body = handler.Value;
                if (!Regex.IsMatch(body, @"%\s*2|\bMod\s+2\b"))
                    continue;

                var assignments = sectionColorRegex.Matches(body).Cast<Match>().ToList();
                if (assignments.Count != 2)
                    continue;

                var bandName = assignments[0].Groups["section"].Value;
                var band = FindControl(bandName) as StiDataBand;
                if (band == null || assignments[1].Groups["section"].Value != bandName)
                    continue;

                var first = ParseScriptColor(assignments[0].Groups["value"].Value, colors);
                var second = ParseScriptColor(assignments[1].Groups["value"].Value, colors);
                if (first == null || second == null)
                    continue;

                // The counter starts from zero: the first branch, "== 0", colors the first row, which is odd.
                if (Regex.IsMatch(body, @"(!=|<>)\s*0|(==|=)\s*1\b"))
                {
                    var temp = first;
                    first = second;
                    second = temp;
                }

                band.OddStyle = AddRowStyle(report, band.Name + "OddRow", first.Value);
                band.EvenStyle = AddRowStyle(report, band.Name + "EvenRow", second.Value);
                converted.Add("the colors of the rows of " + band.Name);
            }
        }

        /// <summary>
        /// A control or a section by its name in the layout.
        /// </summary>
        private StiComponent FindControl(string name)
        {
            StiComponent component;
            return name != null && controlsByName.TryGetValue(name, out component) ? component : null;
        }

        private static string AddRowStyle(StiReport report, string name, Color color)
        {
            var style = new StiStyle(name);
            style.Brush = new StiSolidBrush(color);
            style.AllowUseBrush = true;
            style.AllowUseFont = false;
            style.AllowUseTextBrush = false;
            style.AllowUseHorAlignment = false;
            style.AllowUseVertAlignment = false;
            style.AllowUseBorderFormatting = false;
            style.AllowUseBorderSides = false;
            style.AllowUseImage = false;
            style.AllowUseTextFormat = false;
            style.AllowUseTextOptions = false;

            report.Styles.Add(style);
            return name;
        }

        /// <summary>
        /// A color of the script: Color.White, System.Drawing.Color.Azure, Color.FromArgb(192, 173, 223) or
        /// a member variable set to one of them.
        /// </summary>
        private static Color? ParseScriptColor(string value, Dictionary<string, string> colors)
        {
            var text = value.Trim().TrimEnd(';').Trim();

            string memberValue;
            if (colors.TryGetValue(text, out memberValue))
                text = memberValue;

            var named = Regex.Match(text, @"^(System\.Drawing\.)?Color\.(?<name>\w+)$");
            if (named.Success)
            {
                var color = Color.FromName(named.Groups["name"].Value);
                return color.IsKnownColor ? color : (Color?)null;
            }

            var argb = Regex.Match(text, @"^(System\.Drawing\.)?Color\.FromArgb\s*\((?<values>[\d\s,]+)\)$");
            if (!argb.Success)
                return null;

            var parts = argb.Groups["values"].Value.Split(',')
                .Select(part => int.Parse(part.Trim(), CultureInfo.InvariantCulture))
                .ToArray();

            if (parts.Length == 3)
                return Color.FromArgb(parts[0], parts[1], parts[2]);

            if (parts.Length == 4)
                return Color.FromArgb(parts[0], parts[1], parts[2], parts[3]);

            return null;
        }
        #endregion
    }
}
