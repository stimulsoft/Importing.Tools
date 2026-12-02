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
using System.Linq;
using System.Text;
using Stimulsoft.Report;
using Stimulsoft.Report.Dictionary;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region Expressions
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

            return dataSourceName + "." + GetFieldName(baseExpression);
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
                    sb.Append(dataSourceName).Append('.').Append(GetFieldName(field));
                    sb.Append('.').Append(segments[segments.Count - 1]);
                }
                else
                {
                    sb.Append(dataSourceName).Append('.').Append(GetFieldName(string.Join(".", segments)));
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
    }
}
