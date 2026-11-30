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

using Stimulsoft.Report.Dictionary;
using System;
using System.Collections.Generic;
using System.Data;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The queries of a SQL data source: the text of a query made in the query builder, the parameters.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Consts
        private const string SqlNewLine = "\r\n";
        #endregion

        #region Fields
        // "(System.Int32)(?parameter)": the type of a parameter of a query and its expression
        private static Regex parameterCastRegex = new Regex(@"^\(System\.(\w+)[^)]*\)\s*\((.*)\)$",
            RegexOptions.Compiled | RegexOptions.Singleline);
        #endregion

        #region Methods.SqlExpression
        /// <summary>
        /// Returns a name for the text of a query: every part of "schema.table" goes in its own brackets.
        /// </summary>
        private static string QuoteSqlName(string name)
        {
            var parts = name.Split('.');
            var result = new StringBuilder();

            foreach (var part in parts)
            {
                if (result.Length > 0)
                    result.Append('.');

                result.Append('[').Append(part.Trim().Trim('[', ']')).Append(']');
            }

            return result.ToString();
        }

        /// <summary>
        /// Splits the arguments of a call. The text starts after the opening bracket; the index of the closing
        /// bracket is returned, or -1 when the call is not closed.
        /// </summary>
        private static int SplitSqlArguments(string text, int start, List<string> arguments)
        {
            var depth = 0;
            var inString = false;
            var inName = false;
            var argumentStart = start;

            for (var index = start; index < text.Length; index++)
            {
                var symbol = text[index];

                if (symbol == '\'' && !inName)
                    inString = !inString;

                if (inString)
                    continue;

                if (symbol == '[')
                    inName = true;

                else if (symbol == ']')
                    inName = false;

                if (inName)
                    continue;

                if (symbol == '(')
                {
                    depth++;
                }
                else if (symbol == ')')
                {
                    if (depth == 0)
                    {
                        var last = text.Substring(argumentStart, index - argumentStart).Trim();
                        if (last.Length > 0 || arguments.Count > 0)
                            arguments.Add(last);

                        return index;
                    }

                    depth--;
                }
                else if (symbol == ',' && depth == 0)
                {
                    arguments.Add(text.Substring(argumentStart, index - argumentStart).Trim());
                    argumentStart = index + 1;
                }
            }

            return -1;
        }

        /// <summary>
        /// Returns the SQL of a call of a function of DevExpress, or null when the function has no known
        /// equivalent and stays as it is.
        /// </summary>
        private static string GetSqlFunction(string name, List<string> a)
        {
            switch (name.ToLowerInvariant())
            {
                case "between":
                    return a.Count == 2 ? $"between {a[0]} and {a[1]}" : null;

                case "todecimal":
                case "todouble":
                case "tofloat":
                case "toint":
                case "tolong":
                    return a.Count == 1 ? $"({a[0]})" : null;

                case "tostr":
                    return a.Count == 1 ? $"cast({a[0]} as nvarchar(max))" : null;

                case "getdate":
                    return a.Count == 1 ? $"cast({a[0]} as date)" : null;

                case "getyear":
                    return a.Count == 1 ? $"year({a[0]})" : null;

                case "getmonth":
                    return a.Count == 1 ? $"month({a[0]})" : null;

                case "getday":
                    return a.Count == 1 ? $"day({a[0]})" : null;

                case "now":
                case "localdatetimenow":
                    return a.Count == 0 ? "getdate()" : null;

                case "today":
                case "localdatetimetoday":
                    return a.Count == 0 ? "cast(getdate() as date)" : null;

                case "trim":
                    return a.Count == 1 ? $"ltrim(rtrim({a[0]}))" : null;

                case "isnull":
                    if (a.Count == 1)
                        return $"({a[0]} is null)";

                    return a.Count == 2 ? $"isnull({a[0]}, {a[1]})" : null;

                case "isnullorempty":
                    return a.Count == 1 ? $"({a[0]} is null or {a[0]} = '')" : null;

                case "iif":
                    return a.Count == 3 ? $"case when {a[0]} then {a[1]} else {a[2]} end" : null;

                case "startswith":
                    return a.Count == 2 ? $"({a[0]} like {a[1]} + '%')" : null;

                case "endswith":
                    return a.Count == 2 ? $"({a[0]} like '%' + {a[1]})" : null;

                case "contains":
                    return a.Count == 2 ? $"({a[0]} like '%' + {a[1]} + '%')" : null;

                case "substring":
                    if (a.Count == 3)
                        return $"substring({a[0]}, {a[1]} + 1, {a[2]})";

                    return a.Count == 2 ? $"substring({a[0]}, {a[1]} + 1, len({a[0]}))" : null;

                default:
                    return null;
            }
        }

        private static string GetSqlWord(string word)
        {
            switch (word.ToLowerInvariant())
            {
                case "true":
                    return "1";

                case "false":
                    return "0";

                default:
                    return word;
            }
        }

        /// <summary>
        /// Converts an expression of the query builder, "[Orders.OrderDate] Between(?start, #2024-01-01#)",
        /// to the text of a SQL query. What it does not know stays as it is written.
        /// </summary>
        private static string ConvertSqlExpression(string expression)
        {
            var result = new StringBuilder();
            var index = 0;

            while (index < expression.Length)
            {
                var symbol = expression[index];
                var next = index + 1 < expression.Length ? expression[index + 1] : '\0';

                if (symbol == '\'')
                {
                    // a string, with a doubled quote inside
                    var end = index + 1;
                    while (end < expression.Length && (expression[end] != '\'' ||
                        (end + 1 < expression.Length && expression[end + 1] == '\'')))
                    {
                        end += expression[end] == '\'' ? 2 : 1;
                    }

                    end = Math.Min(end + 1, expression.Length);
                    result.Append(expression, index, end - index);
                    index = end;
                }
                else if (symbol == '[')
                {
                    var end = expression.IndexOf(']', index);
                    if (end < 0)
                        end = expression.Length - 1;

                    result.Append(QuoteSqlName(expression.Substring(index + 1, end - index - 1)));
                    index = end + 1;
                }
                else if (symbol == '#')
                {
                    var end = expression.IndexOf('#', index + 1);
                    if (end < 0)
                        end = expression.Length - 1;

                    result.Append('\'').Append(expression, index + 1, end - index - 1).Append('\'');
                    index = end + 1;
                }
                else if (symbol == '?' && (char.IsLetter(next) || next == '_'))
                {
                    result.Append('@');
                    index++;
                }
                else if (char.IsDigit(symbol))
                {
                    var end = index;
                    while (end < expression.Length && (char.IsDigit(expression[end]) || expression[end] == '.'))
                    {
                        end++;
                    }

                    result.Append(expression, index, end - index);

                    // the suffix of the type of a number: 5s, 10m, 2L
                    if (end < expression.Length && "smfluSMFLU".IndexOf(expression[end]) >= 0 &&
                        (end + 1 == expression.Length || !char.IsLetterOrDigit(expression[end + 1])))
                        end++;

                    index = end;
                }
                else if (char.IsLetter(symbol) || symbol == '_' || symbol == '@')
                {
                    var end = index + 1;
                    while (end < expression.Length && (char.IsLetterOrDigit(expression[end]) || expression[end] == '_'))
                    {
                        end++;
                    }

                    var word = expression.Substring(index, end - index);
                    var bracket = end;
                    while (bracket < expression.Length && expression[bracket] == ' ')
                    {
                        bracket++;
                    }

                    index = end;

                    if (bracket < expression.Length && expression[bracket] == '(' && symbol != '@')
                    {
                        var arguments = new List<string>();
                        var close = SplitSqlArguments(expression, bracket + 1, arguments);

                        if (close > 0)
                        {
                            for (var argumentIndex = 0; argumentIndex < arguments.Count; argumentIndex++)
                            {
                                arguments[argumentIndex] = ConvertSqlExpression(arguments[argumentIndex]);
                            }

                            var function = GetSqlFunction(word, arguments);
                            result.Append(function ?? $"{word}({string.Join(", ", arguments)})");
                            index = close + 1;
                            continue;
                        }
                    }

                    result.Append(GetSqlWord(word));
                }
                else if (symbol == '=' && next == '=')
                {
                    result.Append('=');
                    index += 2;
                }
                else if (symbol == '!' && next == '=')
                {
                    result.Append("<>");
                    index += 2;
                }
                else if (symbol == '&' && next == '&')
                {
                    result.Append("and");
                    index += 2;
                }
                else if (symbol == '|' && next == '|')
                {
                    result.Append("or");
                    index += 2;
                }
                else if (symbol == '!')
                {
                    result.Append("not ");
                    index++;
                }
                else
                {
                    result.Append(symbol);
                    index++;
                }
            }

            return result.ToString();
        }
        #endregion

        #region Methods.SelectQuery
        private static string GetSqlColumn(XmlNode node, Dictionary<string, string> tableReferences)
        {
            var table = node.Attributes["Table"]?.Value ?? string.Empty;
            var name = node.Attributes["Name"]?.Value ?? string.Empty;

            string tableReference;
            if (!tableReferences.TryGetValue(table, out tableReference))
                tableReference = table.Length > 0 ? QuoteSqlName(table) : null;

            var column = tableReference != null ? $"{tableReference}.[{name}]" : $"[{name}]";
            var aggregate = node.Attributes["Aggregate"]?.Value;

            if (string.IsNullOrEmpty(aggregate) || aggregate == "None")
                return column;

            return $"{aggregate.ToLowerInvariant()}({column})";
        }

        private static bool HasAggregate(XmlNode node)
        {
            var aggregate = node.Attributes?["Aggregate"]?.Value;
            return !string.IsNullOrEmpty(aggregate) && aggregate != "None";
        }

        private static XmlNode FindChild(XmlNode node, string name)
        {
            foreach (XmlNode child in node.ChildNodes)
            {
                if (child.Name == name)
                    return child;
            }

            return null;
        }

        /// <summary>
        /// The list of the columns of a query. A name which is taken already gets the name of its table before.
        /// </summary>
        private static string GetSqlColumns(XmlNode columnsNode, Dictionary<string, string> tableReferences,
            List<string> groupColumns)
        {
            var columns = new List<string>();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (XmlNode node in columnsNode.ChildNodes)
            {
                var alias = node.Attributes?["Alias"]?.Value;

                if (node.Name == "AllColumns")
                {
                    var table = node.Attributes["Table"]?.Value ?? string.Empty;
                    string tableReference;
                    columns.Add(tableReferences.TryGetValue(table, out tableReference) ? $"{tableReference}.*" : "*");
                }
                else if (node.Name == "Expression")
                {
                    var expression = ConvertSqlExpression(node.InnerText.Trim());
                    columns.Add(string.IsNullOrEmpty(alias) ? expression : $"{expression} as [{alias}]");
                }
                else if (node.Name == "Column")
                {
                    var name = node.Attributes["Name"]?.Value ?? string.Empty;
                    var column = GetSqlColumn(node, tableReferences);

                    if (HasAggregate(node))
                    {
                        if (string.IsNullOrEmpty(alias))
                            alias = $"{name}_{node.Attributes["Aggregate"].Value}";
                    }
                    else
                    {
                        groupColumns.Add(column);

                        if (string.IsNullOrEmpty(alias) && names.Contains(name))
                        {
                            var table = node.Attributes["Table"]?.Value ?? string.Empty;
                            alias = $"{table.Substring(table.LastIndexOf('.') + 1)}_{name}";
                        }
                    }

                    names.Add(string.IsNullOrEmpty(alias) ? name : alias);
                    columns.Add(string.IsNullOrEmpty(alias) ? column : $"{column} as [{alias}]");
                }
            }

            return columns.Count > 0 ? string.Join("," + SqlNewLine + "  ", columns) : "*";
        }

        private static string GetSqlJoinCondition(XmlNode relationNode, string parentReference, string nestedReference)
        {
            var conditions = new List<string>();

            foreach (XmlNode node in relationNode.ChildNodes)
            {
                if (node.Name != "KeyColumn")
                    continue;

                var parentColumn = node.Attributes["Parent"]?.Value;
                var nestedColumn = node.Attributes["Nested"]?.Value;
                conditions.Add($"{parentReference}.[{parentColumn}] = {nestedReference}.[{nestedColumn}]");
            }

            return conditions.Count > 0 ? string.Join(" and ", conditions) : "1 = 1";
        }

        /// <summary>
        /// The tables of a query with their joins: a table is joined when a relation leads to it from the tables
        /// which the text has already.
        /// </summary>
        private static string GetSqlTables(XmlNode tablesNode, Dictionary<string, string> tableReferences)
        {
            var declarations = new Dictionary<string, string>();
            var tables = new List<string>();
            var relations = new List<XmlNode>();

            foreach (XmlNode node in tablesNode.ChildNodes)
            {
                if (node.Name == "Relation")
                    relations.Add(node);

                if (node.Name != "Table")
                    continue;

                var name = node.Attributes["Name"]?.Value ?? string.Empty;
                var alias = node.Attributes["Alias"]?.Value;
                var key = string.IsNullOrEmpty(alias) ? name : alias;

                if (name.Length == 0 || declarations.ContainsKey(key))
                    continue;

                tables.Add(key);
                tableReferences[key] = string.IsNullOrEmpty(alias) ? QuoteSqlName(name) : $"[{alias}]";
                declarations[key] = string.IsNullOrEmpty(alias) ? QuoteSqlName(name) : $"{QuoteSqlName(name)} [{alias}]";
            }

            if (tables.Count == 0)
                return string.Empty;

            var text = new StringBuilder(declarations[tables[0]]);
            var joined = new HashSet<string>();
            joined.Add(tables[0]);

            var isFound = true;
            while (isFound)
            {
                isFound = false;

                foreach (var relation in relations)
                {
                    var parent = relation.Attributes["Parent"]?.Value ?? string.Empty;
                    var nested = relation.Attributes["Nested"]?.Value ?? string.Empty;

                    if (!declarations.ContainsKey(parent) || !declarations.ContainsKey(nested) ||
                        joined.Contains(parent) == joined.Contains(nested))
                        continue;

                    var isLeft = relation.Attributes["Type"]?.Value == "LeftOuter";
                    var newTable = joined.Contains(parent) ? nested : parent;
                    var join = "inner join";

                    if (isLeft)
                        join = newTable == nested ? "left join" : "right join";

                    var condition = GetSqlJoinCondition(relation, tableReferences[parent], tableReferences[nested]);
                    text.Append($"{SqlNewLine}  {join} {declarations[newTable]} on {condition}");
                    joined.Add(newTable);
                    relations.Remove(relation);
                    isFound = true;
                    break;
                }
            }

            foreach (var table in tables)
            {
                if (!joined.Contains(table))
                    text.Append($"{SqlNewLine}  cross join {declarations[table]}");
            }

            return text.ToString();
        }

        /// <summary>
        /// Returns the text of a query which is made in the query builder: tables, joins, columns, filter,
        /// grouping and sorting.
        /// </summary>
        private static string GetSelectQuery(XmlNode queryNode)
        {
            var tablesNode = FindChild(queryNode, "Tables");
            if (tablesNode == null)
                return string.Empty;

            var tableReferences = new Dictionary<string, string>();
            var groupColumns = new List<string>();
            var tables = GetSqlTables(tablesNode, tableReferences);
            var columnsNode = FindChild(queryNode, "Columns");
            var columns = columnsNode != null ? GetSqlColumns(columnsNode, tableReferences, groupColumns) : "*";

            var text = new StringBuilder("select ");

            if (IsTrue(queryNode, "Distinct"))
                text.Append("distinct ");

            var top = queryNode.Attributes["Top"]?.Value;
            if (!string.IsNullOrEmpty(top) && top != "0")
                text.Append($"top {top} ");

            text.Append($"{columns}{SqlNewLine}from {tables}");

            var filter = FindChild(queryNode, "Filter")?.InnerText.Trim();
            if (!string.IsNullOrEmpty(filter))
                text.Append($"{SqlNewLine}where {ConvertSqlExpression(filter)}");

            var groupingNode = FindChild(queryNode, "Grouping");
            var hasAggregate = false;

            if (columnsNode != null)
            {
                foreach (XmlNode node in columnsNode.ChildNodes)
                {
                    hasAggregate |= HasAggregate(node);
                }
            }

            if (groupingNode != null && groupingNode.ChildNodes.Count > 0)
            {
                groupColumns.Clear();

                foreach (XmlNode node in groupingNode.ChildNodes)
                {
                    groupColumns.Add(GetSqlColumn(node, tableReferences));
                }
            }

            if ((hasAggregate || groupingNode != null) && groupColumns.Count > 0)
                text.Append($"{SqlNewLine}group by {string.Join(", ", groupColumns)}");

            var groupFilter = FindChild(queryNode, "GroupFilter")?.InnerText.Trim();
            if (!string.IsNullOrEmpty(groupFilter))
                text.Append($"{SqlNewLine}having {ConvertSqlExpression(groupFilter)}");

            var sortingNode = FindChild(queryNode, "Sorting");
            var sortColumns = new List<string>();

            if (sortingNode != null)
            {
                foreach (XmlNode node in sortingNode.ChildNodes)
                {
                    var direction = IsTrue(node, "Descending") ? " desc" : string.Empty;
                    sortColumns.Add(GetSqlColumn(node, tableReferences) + direction);
                }
            }

            if (sortColumns.Count > 0)
                text.Append($"{SqlNewLine}order by {string.Join(", ", sortColumns)}");

            return text.ToString();
        }
        #endregion

        #region Methods.SqlParameters
        private static int GetSqlParameterType(string typeName)
        {
            switch (typeName)
            {
                case "String":
                    return (int)SqlDbType.NVarChar;

                case "Int16":
                    return (int)SqlDbType.SmallInt;

                case "Int32":
                    return (int)SqlDbType.Int;

                case "Int64":
                    return (int)SqlDbType.BigInt;

                case "Decimal":
                    return (int)SqlDbType.Decimal;

                case "Double":
                    return (int)SqlDbType.Float;

                case "Single":
                    return (int)SqlDbType.Real;

                case "Boolean":
                    return (int)SqlDbType.Bit;

                case "DateTime":
                    return (int)SqlDbType.DateTime;

                case "Guid":
                    return (int)SqlDbType.UniqueIdentifier;

                default:
                    return (int)SqlDbType.Variant;
            }
        }

        // The number of the type of a parameter belongs to the provider: only the types of MS SQL are known.
        private int GetProviderParameterType(string typeName)
        {
            return sqlProvider.Length == 0 ? GetSqlParameterType(typeName) : 0;
        }

        /// <summary>
        /// A parameter of a query: "(System.Int32)(?orderId)" is the type and the expression of its value,
        /// which is a parameter of the report as a rule.
        /// </summary>
        private void ProcessQueryParameter(XmlNode node, StiSqlSource dataSource)
        {
            var parameter = new StiDataParameter();
            parameter.Name = node.Attributes["Name"]?.Value ?? string.Empty;

            var text = node.InnerText.Trim();
            var type = node.Attributes["Type"]?.Value ?? string.Empty;
            var match = parameterCastRegex.Match(text);

            if (match.Success)
            {
                parameter.Type = GetProviderParameterType(match.Groups[1].Value);
                parameter.Expression = TranslateExpression(match.Groups[2].Value, parameter.Name) ?? string.Empty;
            }
            else if (type == "DevExpress.DataAccess.Expression")
            {
                parameter.Type = GetProviderParameterType(string.Empty);
                parameter.Expression = text.Length > 0
                    ? TranslateExpression(text, parameter.Name) ?? string.Empty
                    : string.Empty;
            }
            else
            {
                // a constant: a number goes as it is, a text and a date go as a string
                var typeName = type.StartsWith("System.", StringComparison.Ordinal) ? type.Substring(7) : type;
                var isNumber = typeName.StartsWith("Int", StringComparison.Ordinal) || typeName == "Decimal" ||
                    typeName == "Double" || typeName == "Single";

                parameter.Type = GetProviderParameterType(typeName);

                if (typeName == "Boolean")
                    parameter.Expression = text.ToLowerInvariant();

                else if (text.Length > 0)
                    parameter.Expression = isNumber ? text : $"\"{text.Replace("\\", "\\\\").Replace("\"", "\\\"")}\"";
            }

            dataSource.Parameters.Add(parameter);
        }
        #endregion

        #region Methods.ListParameters
        /// <summary>
        /// A parameter of a query whose value is a list: the query has no parameter for many values, so the
        /// list goes to the text of the query, "In (@ids)" becomes "In ({ids.ToQueryString()})".
        /// </summary>
        private void SetListParameters(StiSqlSource dataSource)
        {
            for (var index = dataSource.Parameters.Count - 1; index >= 0; index--)
            {
                var parameter = dataSource.Parameters[index];
                var expression = parameter.Expression ?? string.Empty;

                if (!listParameters.Contains(expression) || string.IsNullOrEmpty(dataSource.SqlCommand))
                    continue;

                var variable = report.Dictionary.Variables[expression];
                var isText = variable == null || variable.Type == typeof(StringList) ||
                    variable.Type == typeof(DateTimeList) || variable.Type == typeof(GuidList);
                var list = isText ? $"{{{expression}.ToQueryString(\"'\")}}" : $"{{{expression}.ToQueryString()}}";
                var pattern = "@" + Regex.Escape(parameter.Name.TrimStart('@')) + @"(?![A-Za-z0-9_])";

                if (!Regex.IsMatch(dataSource.SqlCommand, pattern))
                    continue;

                dataSource.SqlCommand = Regex.Replace(dataSource.SqlCommand, pattern, list.Replace("$", "$$"));
                dataSource.Parameters.RemoveAt(index);
            }
        }
        #endregion

        #region Methods.Connection
        /// <summary>
        /// The connection string of the parameters of a connection: the server and the database of MS SQL,
        /// or the file of SQLite.
        /// </summary>
        private static string GetConnectionString(Dictionary<string, string> parameters, string providerKey)
        {
            string server;
            string database;
            string userId;
            string password;
            string integratedSecurity;

            parameters.TryGetValue("server", out server);
            parameters.TryGetValue("database", out database);
            parameters.TryGetValue("userid", out userId);
            parameters.TryGetValue("password", out password);
            parameters.TryGetValue("useintegratedsecurity", out integratedSecurity);

            var provider = (providerKey ?? string.Empty).ToLowerInvariant();

            if (provider.Contains("sqlite"))
                return $"Data Source={database};";

            if (provider.Contains("oracle"))
                return $"Data Source={server};User Id={userId};Password={password};";

            // the other servers take the same parts under the names which all of them know
            if (provider.Length > 0 && !provider.Contains("mssql"))
            {
                string port;
                parameters.TryGetValue("port", out port);
                var portPart = string.IsNullOrEmpty(port) ? string.Empty : $"Port={port};";

                return $"Server={server};{portPart}Database={database};User Id={userId};Password={password};";
            }

            if (!string.IsNullOrEmpty(userId))
                return $"Server={server};Initial Catalog={database};User ID={userId};Password={password};";

            var isIntegrated = !string.Equals(integratedSecurity, "false", StringComparison.OrdinalIgnoreCase);
            var security = isIntegrated ? "True" : "False";

            return $"Server={server};Initial Catalog={database};Integrated Security={security};";
        }
        #endregion
    }
}
