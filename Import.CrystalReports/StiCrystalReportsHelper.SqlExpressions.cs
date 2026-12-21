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
using CrystalDecisions.CrystalReports.Engine;
using Import.CrystalReports.Formulas;
using Stimulsoft.Report.Dictionary;
using RasData = CrystalDecisions.ReportAppServer.DataDefModel;

namespace Import.CrystalReports
{
    public sealed partial class StiCrystalReportsHelper
    {
        #region Consts.SqlExpressions
        private const string SqlIdentifier =
            @"(?:[\p{L}_][\p{L}\d_]*|""[^""{}\r\n]+""|\[[^\]{}\r\n]+\]|`[^`{}\r\n]+`)";

        private const RegexOptions SqlOptions = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

        private const string SqlField = @"(?:" + SqlIdentifier + @"\s*\.\s*)?" + SqlIdentifier;

        private static readonly Regex ColumnExpression = new Regex(
            @"\A(?:(?<table>" + SqlIdentifier + @")\s*\.\s*)?(?<column>" + SqlIdentifier + @")\z");

        private static readonly Regex FunctionExpression = new Regex(
            @"\A(?<function>UPPER|LOWER|LTRIM|RTRIM|ABS|TO_NUMBER)\s*\(\s*(?<left>" + SqlField + @")\s*\)\z",
            SqlOptions);

        private static readonly Regex OdbcDateExpression = new Regex(
            @"\A\{fn\s+(?<date>YEAR|MONTH|DAYOFMONTH)\s*\(\s*(?<left>" + SqlField + @")\s*\)\s*\}\z", SqlOptions);

        private static readonly Regex RightExpression = new Regex(
            @"\ARIGHT\s*\(\s*CSTR\s*\(\s*(?<left>" + SqlField + @")\s*\)\s*,\s*(?<digits>[1-9][0-9]?)\s*\)\z",
            SqlOptions);

        private static readonly Regex CurrentUserExpression = new Regex(@"\ASELECT\s+CURRENT_USER\z", SqlOptions);

        private static readonly Regex AggregateExpression = new Regex(
            @"\ASELECT\s+(?:COUNT\s*\(\s*\*\s*\)|SUM\s*\(\s*(?<sum>" + SqlIdentifier + @")\s*\))\s+FROM\s+" +
            @"(?:(?<schema>" + SqlIdentifier + @")\s*\.\s*)?(?<inner>" + SqlIdentifier + @")\s+WHERE\s+" +
            @"(?<key>" + SqlIdentifier + @")\s*=\s*(?<left>" + SqlIdentifier + @"\s*\.\s*" + SqlIdentifier + @")\z",
            SqlOptions);

        private static readonly Regex BinaryExpression = new Regex(
            @"\A(?<left>" + SqlField + @")\s*(?<op>\+|-|\*|\|\||&)\s*" +
            @"(?:'(?<separator>[ ,.-]{0,8})'\s*\k<op>\s*)?(?<right>" + SqlField + @")\z");
        #endregion

        #region Fields.SqlExpressions
        private readonly Dictionary<StiSqlSource, List<string>> sqlProjections =
            new Dictionary<StiSqlSource, List<string>>();
        private readonly HashSet<StiDataColumn> projectedColumns = new HashSet<StiDataColumn>();
        private readonly HashSet<string> skippedSqlFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        #endregion

        #region Methods.SqlExpressions
        private void AddSqlExpressionFields(ReportDocument report, IStiTreeLog log)
        {
            skippedSqlFields.Clear();

            try
            {
                foreach (SQLExpressionFieldDefinition field in report.DataDefinition.SQLExpressionFields)
                {
                    var name = field.FormulaName?.Trim('{', '}');
                    if (string.IsNullOrEmpty(name) || !name.StartsWith("%", StringComparison.Ordinal))
                        continue;

                    var reference = ResolveSqlExpression(field);
                    if (reference == null)
                    {
                        if (field.UseCount > 0)
                            WarnSqlField(name);

                        continue;
                    }

                    htFieldNameConversion[name] = reference.Expression;
                    resolver.AddReference(name, reference);
                    log.WriteNode("SQL expression: ", $"{name} -> {reference.Expression}");
                }
            }
            catch (Exception ex)
            {
                warningList.Add(new StiWarning($"SQL expression fields: {ex.Message}",
                    "Some SQL expression fields could not be read."));
            }
        }

        /// <summary>
        /// Resolve a direct reference or rebuild a known operation from columns of one ordinary table.
        /// Never append the original SQL expression to the query, or modify commands and stored procedures.
        /// </summary>
        private StiCrystalReference ResolveSqlExpression(SQLExpressionFieldDefinition field)
        {
            var text = field.Text?.Trim();
            if (string.IsNullOrEmpty(text))
                return null;

            if (text[0] == '(' && text[text.Length - 1] == ')')
                text = text.Substring(1, text.Length - 2).Trim();

            if (ColumnExpression.IsMatch(text))
            {
                var column = FindSqlField(text);
                if (column == null)
                    return null;

                return new StiCrystalReference(column.Expression, column.Type)
                {
                    DataSourceName = column.DataSourceName,
                    ColumnName = column.ColumnName
                };
            }

            if (field.UseCount == 0)
                return null;

            if (CurrentUserExpression.IsMatch(text) && htTableNameToDataSource.Count == 1 &&
                mainDataSource is StiSqlSource single && IsProjectionSource(single))
                return AddProjection(field, single, "CURRENT_USER");

            var match = FunctionExpression.Match(text);
            if (!match.Success)
                match = OdbcDateExpression.Match(text);
            if (!match.Success)
                match = RightExpression.Match(text);
            if (!match.Success)
                match = AggregateExpression.Match(text);
            if (!match.Success)
                match = BinaryExpression.Match(text);

            if (!match.Success)
                return null;

            var left = FindSqlField(match.Groups["left"].Value);
            if (left == null)
                return null;

            var source = stimulReport.Dictionary.DataSources[left.DataSourceName] as StiSqlSource;
            if (!IsProjectionSource(source))
                return null;

            var value = GetSqlColumn(source, left);
            if (value == null)
                return null;

            var function = match.Groups["function"];
            if (function.Success)
            {
                var name = function.Value.ToUpperInvariant();
                if (name == "TO_NUMBER" && !(source is StiOracleSource))
                    return null;

                value = $"{name}({value})";
            }
            else if (match.Groups["date"].Success)
            {
                if (!(source is StiOdbcSource))
                    return null;

                var name = match.Groups["date"].Value.ToUpperInvariant();
                value = EscapeBraces("{fn " + name + "(" + value + ")}");
            }
            else if (match.Groups["digits"].Success)
            {
                if (!(source is StiOdbcSource))
                    return null;

                var count = match.Groups["digits"].Value;
                value = $"RIGHT(CSTR({value}), {count})";
            }
            else if (match.Groups["inner"].Success)
            {
                if (source.GetType() != typeof(StiSqlSource))
                    return null;

                value = GetAggregateSql(source, match, value);
            }
            else
            {
                var right = FindSqlField(match.Groups["right"].Value);
                if (right == null || right.DataSourceName != left.DataSourceName)
                    return null;

                var second = GetSqlColumn(source, right);
                if (second == null)
                    return null;

                var op = match.Groups["op"].Value;
                var separator = match.Groups["separator"];
                value = separator.Success
                    ? $"{value} {op} '{separator.Value}' {op} {second}"
                    : $"{value} {op} {second}";
            }

            return AddProjection(field, source, value);
        }

        private bool IsProjectionSource(StiSqlSource source)
        {
            return source != null && rasTables.TryGetValue(source.Alias, out var table) &&
                !(table is RasData.CommandTable) && !(table is RasData.Procedure) &&
                htDataSourceToNameWithRelation.ContainsKey(source);
        }

        // A single correlated COUNT(*) or SUM(column). Only names come from the template.
        private static string GetAggregateSql(StiSqlSource source, Match match, string column)
        {
            var names = match.Groups;
            var table = QuoteSqlName(source, UnquoteIdentifier(names["inner"].Value));
            if (names["schema"].Success)
                table = QuoteSqlName(source, UnquoteIdentifier(names["schema"].Value)) + "." + table;

            var key = QuoteSqlName(source, UnquoteIdentifier(names["key"].Value));
            var operation = names["sum"].Success
                ? "SUM(crq." + QuoteSqlName(source, UnquoteIdentifier(names["sum"].Value)) + ")"
                : "COUNT(*)";
            return $"(select {operation} from {table} crq where crq.{key} = crs.{column})";
        }

        private StiCrystalReference AddProjection(SQLExpressionFieldDefinition field, StiSqlSource source, string value)
        {
            if (!sqlProjections.TryGetValue(source, out var projections))
            {
                projections = new List<string>();
                sqlProjections.Add(source, projections);
            }

            var index = projections.Count;
            string alias;
            do
            {
                alias = $"CrystalExpr{++index}";
            }
            while (source.Columns.Cast<StiDataColumn>().Any(c =>
                string.Equals(c.NameInSource, alias, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(c.Name, alias, StringComparison.OrdinalIgnoreCase)));

            var type = ConvertType(field.ValueType);
            var projected = new StiDataColumn(alias, alias, field.Name, type);
            source.Columns.Add(projected);
            projectedColumns.Add(projected);
            projections.Add($"{value} as {QuoteSqlName(source, alias)}");

            return new StiCrystalReference($"{htDataSourceToNameWithRelation[source]}{alias}", type)
            {
                DataSourceName = source.Name,
                ColumnName = alias
            };
        }

        private StiCrystalReference FindSqlField(string text)
        {
            var match = ColumnExpression.Match(text);
            if (!match.Success)
                return null;

            var table = UnquoteIdentifier(match.Groups["table"].Value);
            var name = UnquoteIdentifier(match.Groups["column"].Value);
            StiCrystalReference found = null;

            foreach (string alias in htTableNameToDataSource.Keys)
            {
                if (table.Length > 0 && !string.Equals(table, alias, StringComparison.OrdinalIgnoreCase))
                    continue;

                var reference = resolver.GetReference(alias + "." + name);
                if (reference == null)
                    continue;

                if (found != null)
                    return null;

                found = reference;
            }

            return found;
        }

        private static string UnquoteIdentifier(string value)
        {
            return value.Length > 1 && (value[0] == '[' || value[0] == '`' || value[0] == '"')
                ? value.Substring(1, value.Length - 2)
                : value;
        }

        private static string QuoteSqlName(StiSqlSource source, string name)
        {
            return UsesQuotedNames(source)
                ? "\"" + name.Replace("\"", "\"\"") + "\""
                : "[" + name.Replace("]", "]]") + "]";
        }

        private static string GetTextFieldPattern(string name)
        {
            var pattern = Regex.Escape(name);
            return name.StartsWith("%", StringComparison.Ordinal) ? @"(?<=\{)" + pattern + @"(?=\})" : pattern;
        }

        private string GetSQLExpressionField(FieldObject obj)
        {
            return ResolveSqlText(obj.DataSource.FormulaName);
        }

        private string RemoveSQLExpressionFields(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf("{%", StringComparison.Ordinal) < 0)
                return text;

            return Regex.Replace(text, @"\{%[^{}]*\}", match => ResolveSqlText(match.Value));
        }

        private string ResolveSqlText(string token)
        {
            if (string.IsNullOrEmpty(token))
                return string.Empty;

            var name = token.Trim('{', '}');
            var reference = resolver.GetReference(name);
            if (reference != null)
                return "{" + reference.Expression + "}";

            WarnSqlField(name);
            return string.Empty;
        }

        private void WarnSqlField(string name)
        {
            if (skippedSqlFields.Add(name))
            {
                warningList.Add(new StiWarning($"SQL expression '{{{name}}}' could not be mapped to a table",
                    "Add the expression to the query manually and bind the field to its result column."));
            }
        }
        #endregion
    }
}
