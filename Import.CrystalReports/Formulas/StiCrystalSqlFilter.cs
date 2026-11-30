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
using System.Text.RegularExpressions;

namespace Import.CrystalReports.Formulas
{
    /// <summary>
    /// Writes a record selection formula of Crystal as a condition of SQL, as Crystal itself sends the selection to
    /// the server. The imported report kept the selection only as a filter of the data band: the query read the
    /// whole table and the report threw the rows away. The condition is added to the query and the filter of the
    /// band stays, so the condition must only never lose a row which the filter accepts. That is why it takes the
    /// forms which mean the same in SQL and in the report (a field compared with a parameter or a constant, a range,
    /// a list, and, or) and gives null for anything else: a function, a formula, the order or the inequality of
    /// strings, which depend on the collation of the database.
    /// </summary>
    public class StiCrystalSqlFilter
    {
        #region Consts
        private static readonly string[] Comparisons = { "=", "<>", "<", ">", "<=", ">=" };

        private static readonly Type[] IntegerTypes =
        {
            typeof(byte), typeof(short), typeof(int), typeof(long), typeof(sbyte), typeof(ushort), typeof(uint),
            typeof(ulong)
        };

        private static readonly Regex PlainNumber =new Regex(@"^\d+(\.\d+)?$", RegexOptions.Compiled);
        #endregion

        #region Fields
        private readonly IStiCrystalResolver resolver;
        private readonly Func<StiCrystalReference, string> getColumn;
        private readonly string dateFormat;
        private bool usesStrings;
        #endregion

        #region Methods
        /// <summary>
        /// Returns the condition of SQL, or null if a part of the formula has no certain form in SQL.
        /// </summary>
        public string Translate(string formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
                return null;

            try
            {
                usesStrings = false;
                return TranslateCondition(StiCrystalParser.Parse(formula));
            }
            catch (StiCrystalFormulaException)
            {
                return null;
            }
        }

        private string TranslateCondition(StiCrystalNode node)
        {
            if (node == null)
                throw Unsupported(node);

            switch (node.Kind)
            {
                case StiCrystalNodeKind.Sequence:
                    if (node.Children.Count != 1)
                        throw Unsupported(node);

                    return TranslateCondition(node.Children[0]);

                case StiCrystalNodeKind.Unary:
                    return TranslateNot(node);

                case StiCrystalNodeKind.Binary:
                    return TranslateBinary(node);

                case StiCrystalNodeKind.Reference:
                    return TranslateBooleanField(node);

                case StiCrystalNodeKind.Call:
                    return TranslateIsNull(node);

                default:
                    throw Unsupported(node);
            }
        }

        /// <summary>
        /// Not turns "may accept more rows" into "may accept fewer rows", so it is taken only over the comparisons
        /// which are exact: without strings.
        /// </summary>
        private string TranslateNot(StiCrystalNode node)
        {
            if (node.Text != "not")
                throw Unsupported(node);

            var usedStrings = usesStrings;
            usesStrings = false;
            var condition = TranslateCondition(node.Children[0]);
            if (usesStrings)
                throw Unsupported(node);

            usesStrings = usedStrings;
            return $"NOT ({condition})";
        }

        private string TranslateBinary(StiCrystalNode node)
        {
            var left = node.Children[0];
            var right = node.Children[1];
            if (node.Text == "and" || node.Text == "or")
                return $"({TranslateCondition(left)} {node.Text.ToUpperInvariant()} {TranslateCondition(right)})";

            if (node.Text == "in")
                return TranslateIn(left, right);

            if (!Comparisons.Contains(node.Text))
                throw Unsupported(node);

            var list = GetMultiValueParameter(right);
            if (list != null && (node.Text == "=" || node.Text == "<>"))
            {
                var listCode = GetListCode(list, node, GetOperandType(left));
                return $"{TranslateOperand(left)} {(node.Text == "=" ? "IN" : "NOT IN")} ({listCode})";
            }

            CheckOperator(node, GetOperandType(left));
            CheckOperator(node, GetOperandType(right));
            return $"{TranslateOperand(left)} {node.Text} {TranslateOperand(right)}";
        }

        /// <summary>
        /// The equality of strings in SQL ignores the case and the trailing spaces by most collations, so it accepts
        /// more rows than the filter of the band, which is safe. The inequality and the order of strings could
        /// lose rows.
        /// </summary>
        private void CheckOperator(StiCrystalNode node, Type type)
        {
            if (type != typeof(string))
                return;

            if (node.Text != "=")
                throw Unsupported(node);

            usesStrings = true;
        }

        /// <summary>
        /// The operator In with a range ({f} in 1 to 5), a list ({f} in [1, 2]) or a multi-value parameter.
        /// </summary>
        private string TranslateIn(StiCrystalNode left, StiCrystalNode right)
        {
            var operand = TranslateOperand(left);
            var type = GetOperandType(left);
            if (type == typeof(string))
                usesStrings = true;

            if (right.Kind == StiCrystalNodeKind.Range)
                return TranslateRange(operand, type, right);

            var list = GetMultiValueParameter(right);
            if (list != null)
                return $"{operand} IN ({GetListCode(list, right, type)})";

            if (right.Kind != StiCrystalNodeKind.Array || right.Children.Count == 0)
                throw Unsupported(right);

            if (right.Children.Any(c => c.Kind == StiCrystalNodeKind.Range))
            {
                var parts = right.Children.Select(c => c.Kind == StiCrystalNodeKind.Range
                    ? TranslateRange(operand, type, c)
                    : $"{operand} = {TranslateOperand(c)}");
                return "(" + string.Join(" OR ", parts) + ")";
            }

            return $"{operand} IN ({string.Join(", ", right.Children.Select(TranslateOperand))})";
        }

        /// <summary>
        /// A range with both bounds: to includes them, an underscore at a side excludes the bound of this side.
        /// </summary>
        private string TranslateRange(string operand, Type type, StiCrystalNode range)
        {
            if (range.Children.Count != 2 || type == typeof(string) ||
                range.Text != "to" && range.Text != "_to" && range.Text != "to_" && range.Text != "_to_")
                throw Unsupported(range);

            var from = range.Text.StartsWith("_") ? ">" : ">=";
            var to = range.Text.EndsWith("_") ? "<" : "<=";
            return $"({operand} {from} {TranslateOperand(range.Children[0])} AND " +
                $"{operand} {to} {TranslateOperand(range.Children[1])})";
        }

        private string TranslateBooleanField(StiCrystalNode node)
        {
            if (GetOperandType(node) != typeof(bool) || IsParameter(node))
                throw Unsupported(node);

            return $"{TranslateOperand(node)} = 1";
        }

        private string TranslateIsNull(StiCrystalNode node)
        {
            if (!string.Equals(node.Text, "isnull", StringComparison.OrdinalIgnoreCase) || node.Children.Count != 1 ||
                node.Children[0].Kind != StiCrystalNodeKind.Reference || IsParameter(node.Children[0]))
                throw Unsupported(node);

            return $"{TranslateOperand(node.Children[0])} IS NULL";
        }

        private string TranslateOperand(StiCrystalNode node)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.Number:
                    if (!PlainNumber.IsMatch(node.Text))
                        throw Unsupported(node);

                    return node.Text;

                case StiCrystalNodeKind.String:
                    // A brace would start an expression of Stimulsoft inside the text of the query
                    if (node.Text.IndexOfAny(new[] { '{', '}' }) >= 0)
                        throw Unsupported(node);

                    return "'" + node.Text.Replace("'", "''") + "'";

                case StiCrystalNodeKind.Boolean:
                    return node.Text == "true" ? "1" : "0";

                case StiCrystalNodeKind.Unary:
                    if (node.Text != "-" || node.Children[0].Kind != StiCrystalNodeKind.Number)
                        throw Unsupported(node);

                    return "-" + TranslateOperand(node.Children[0]);

                case StiCrystalNodeKind.Sequence:
                    if (node.Children.Count != 1)
                        throw Unsupported(node);

                    return TranslateOperand(node.Children[0]);

                case StiCrystalNodeKind.Reference:
                    return IsParameter(node) ? TranslateParameter(node) : TranslateField(node);

                default:
                    throw Unsupported(node);
            }
        }

        private string TranslateField(StiCrystalNode node)
        {
            var reference = resolver.ResolveReference(node.Text);
            var column = reference != null && !string.IsNullOrEmpty(reference.ColumnName) ? getColumn(reference) : null;
            if (column == null)
                throw Unsupported(node);

            return column;
        }

        /// <summary>
        /// A parameter with one value is written by an expression of Stimulsoft inside the text of the query.
        /// </summary>
        private string TranslateParameter(StiCrystalNode node)
        {
            var reference = resolver.ResolveReference(node.Text);
            if (reference == null || reference.IsRange || reference.IsMultiValue)
                throw Unsupported(node);

            if (reference.Type == typeof(DateTime))
                return "'{" + reference.Expression + ".ToString(\"" + dateFormat + "\")}'";

            if (reference.Type == typeof(string))
                return "'{" + reference.Expression + ".Replace(\"'\", \"''\")}'";

            // The text of a number has the decimal separator of the culture, SQL takes only a point
            if (reference.Type == typeof(double))
                return "{" + reference.Expression + ".ToString().Replace(\",\", \".\")}";

            throw Unsupported(node);
        }

        private StiCrystalReference GetMultiValueParameter(StiCrystalNode node)
        {
            if (node.Kind != StiCrystalNodeKind.Reference || !IsParameter(node))
                return null;

            var reference = resolver.ResolveReference(node.Text);
            return reference != null && reference.IsMultiValue && !reference.IsRange ? reference : null;
        }

        /// <summary>
        /// The values of a multi-value parameter, joined by ToQueryString. It writes the numbers by the culture, and
        /// a decimal comma would split a number in two, so the list is taken only for a field of integers; the
        /// strings are not taken at all, an apostrophe in a value would break the query.
        /// </summary>
        private static string GetListCode(StiCrystalReference list, StiCrystalNode node, Type fieldType)
        {
            if (list.Type != typeof(double) || !IntegerTypes.Contains(fieldType))
                throw Unsupported(node);

            return "{" + list.Expression + ".ToQueryString()}";
        }

        private Type GetOperandType(StiCrystalNode node)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.String:
                    return typeof(string);

                case StiCrystalNodeKind.Boolean:
                    return typeof(bool);

                case StiCrystalNodeKind.Reference:
                    return resolver.ResolveReference(node.Text)?.Type;

                case StiCrystalNodeKind.Sequence:
                    return node.Children.Count == 1 ? GetOperandType(node.Children[0]) : null;

                default:
                    return typeof(double);
            }
        }

        private static bool IsParameter(StiCrystalNode node)
        {
            return node.Text.StartsWith("?");
        }

        private static StiCrystalFormulaException Unsupported(StiCrystalNode node)
        {
            return new StiCrystalFormulaException("The formula has no certain form in SQL", node?.Position ?? 0);
        }
        #endregion

        /// <summary>
        /// Creates the writer. getColumn gives the name of a field in the query, quoted for the database, or null
        /// if the field is not a column of the table of the query; dateFormat is the format of a date literal.
        /// </summary>
        public StiCrystalSqlFilter(IStiCrystalResolver resolver, Func<StiCrystalReference, string> getColumn,
            string dateFormat)
        {
            this.resolver = resolver;
            this.getColumn = getColumn;
            this.dateFormat = dateFormat;
        }
    }
}
