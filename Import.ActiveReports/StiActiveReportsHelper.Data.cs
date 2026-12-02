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
using System.IO;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Report;
using Stimulsoft.Report.Dictionary;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region DataSources
        private StiDataSource ProcessDataSources(XmlNode baseNode, StiReport report)
        {
            StiDataSource dataSource = null;
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "OleDbDataSource":
                        dataSource = ProcessOleDbDataSource(node, report);
                        break;

                    case "SqlDbDataSource":
                        dataSource = ProcessSqlDbDataSource(node, report);
                        break;

                    case "DbDataSource":
                        dataSource = ProcessDbDataSource(node, report);
                        break;

                    case "XmlDataSource":
                        dataSource = ProcessXmlDataSource(node, report);
                        break;

                    case "CsvDataSource":
                        dataSource = ProcessCsvDataSource(node, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
            return dataSource;
        }

        private StiDataSource ProcessOleDbDataSource(XmlNode baseNode, StiReport report)
        {
            var databaseName = CreateDatabaseName(report, "OleDbConnection");
            var dataBase = new StiOleDbDatabase(databaseName, string.Empty);
            string encryptedConnection = null;
            var dataSource = new StiOleDbSource(databaseName, dataSourceName, dataSourceName);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Connect":
                        dataBase.ConnectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        encryptedConnection = node.Name;
                        break;

                    case "SQL":
                        dataSource.SqlCommand = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            CheckConnectionString(baseNode, encryptedConnection, dataBase.ConnectionString, databaseName, dataSource);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        private StiDataSource ProcessSqlDbDataSource(XmlNode baseNode, StiReport report)
        {
            var databaseName = CreateDatabaseName(report, "SqlDbConnection");
            var dataBase = new StiSqlDatabase(databaseName, string.Empty);
            string encryptedConnection = null;
            var dataSource = new StiSqlSource(databaseName, dataSourceName, dataSourceName);

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Connect":
                        dataBase.ConnectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        encryptedConnection = node.Name;
                        break;

                    case "SQL":
                        dataSource.SqlCommand = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            CheckConnectionString(baseNode, encryptedConnection, dataBase.ConnectionString, databaseName, dataSource);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// A data source of a managed provider of ADO.NET, its name is the name of the provider.
        /// ActiveReports writes only the provider of SQLite so.
        /// </summary>
        private StiDataSource ProcessDbDataSource(XmlNode baseNode, StiReport report)
        {
            var provider = baseNode.Attributes["Name"]?.Value ?? string.Empty;
            var connectionString = string.Empty;
            var sql = string.Empty;
            string encryptedConnection = null;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Name":
                        break;

                    case "Connect":
                        connectionString = node.Value;
                        break;

                    case "ConnectE":
                    case "ConnectF":
                        encryptedConnection = node.Name;
                        break;

                    case "SQL":
                        sql = ConvertSqlParameters(node.Value, report);
                        break;

                    default:
                        ThrowError(baseNode.Name, "#" + node.Name);
                        break;
                }
            }

            if (!provider.Equals("SQLite", StringComparison.OrdinalIgnoreCase))
            {
                ThrowError(null, null, $"The data provider '{provider}' is not supported, " +
                    "the data source is imported without a connection.");

                var tableSource = new StiDataTableSource(string.Empty, dataSourceName, dataSourceName);
                report.Dictionary.DataSources.Add(tableSource);
                return tableSource;
            }

            var databaseName = CreateDatabaseName(report, "SQLiteConnection");
            var dataBase = new StiSQLiteDatabase(databaseName, connectionString);
            var dataSource = new StiSQLiteSource(databaseName, dataSourceName, dataSourceName, sql);

            CheckConnectionString(baseNode, encryptedConnection, connectionString, databaseName, dataSource);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// An XML file and the XPath of its rows. The database of Stimulsoft makes a table of every path of
        /// the elements: CUSTOMERS_CUSTOMER_ORDER, the columns are the attributes (@id) and the child elements,
        /// a child table is joined to its parent by the column relationId.
        /// </summary>
        private StiDataSource ProcessXmlDataSource(XmlNode baseNode, StiReport report)
        {
            var path = baseNode.Attributes["FileURL"]?.Value ?? string.Empty;
            var pattern = baseNode.Attributes["Pattern"]?.Value ?? string.Empty;

            foreach (XmlNode node in baseNode.Attributes)
            {
                if (node.Name != "FileURL" && node.Name != "Pattern")
                    ThrowError(baseNode.Name, "#" + node.Name);
            }

            xmlDatabaseName = CreateDatabaseName(report, "XmlConnection");
            var dataBase = new StiXmlDatabase(xmlDatabaseName, path);
            dataBase.CastToColumnType = StiColumnTypeProcessing.CastToColumnType;

            xmlTablePath = GetXmlTablePath(path, pattern);

            var dataSource = new StiDataTableSource(xmlDatabaseName + "." + GetXmlTableName(xmlTablePath),
                dataSourceName, dataSourceName);

            xmlSources[GetXmlTableName(xmlTablePath)] = dataSource;

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// A CSV file, the connection string lists the path, the separator and the columns with their types:
        /// Path=Data\Orders.csv;Locale=en-US;ColumnsSeparator=,;HasHeaders=True;Columns=Name,Price(Float).
        /// </summary>
        private StiDataSource ProcessCsvDataSource(XmlNode baseNode, StiReport report)
        {
            var options = ParseCsvConnectionString(baseNode.Attributes["ConnectionString"]?.Value);

            string path;
            options.TryGetValue("Path", out path);
            path = path ?? string.Empty;

            string separator;
            options.TryGetValue("ColumnsSeparator", out separator);
            if (separator == "\\t")
                separator = "\t";

            string hasHeaders;
            if (options.TryGetValue("HasHeaders", out hasHeaders) &&
                hasHeaders.Equals("False", StringComparison.OrdinalIgnoreCase))
            {
                ThrowError(null, null, "A CSV file without the row of the headers is not supported: " +
                    "the first row of the file is read as the names of the columns.");
            }

            string columns;
            if (options.TryGetValue("Columns", out columns))
                ParseCsvColumns(columns);

            if (string.IsNullOrEmpty(separator))
                separator = null;

            var databaseName = CreateDatabaseName(report, "CsvConnection");
            var dataBase = new StiCsvDatabase(databaseName, path, 0, separator);
            dataBase.CastToColumnType = StiColumnTypeProcessing.CastToColumnType;

            var table = Path.GetFileNameWithoutExtension(path.Replace('\\', '/'));
            var dataSource = new StiDataTableSource(databaseName + "." + table, dataSourceName, dataSourceName);

            report.Dictionary.Databases.Add(dataBase);
            report.Dictionary.DataSources.Add(dataSource);
            return dataSource;
        }

        /// <summary>
        /// Splits the connection string of a CSV file into its options. The separator of the columns can be
        /// the semicolon, the separator of the options as well.
        /// </summary>
        private static Dictionary<string, string> ParseCsvConnectionString(string connectionString)
        {
            var options = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(connectionString))
                return options;

            var parts = connectionString.Split(';');
            for (var index = 0; index < parts.Length; index++)
            {
                var part = parts[index];
                var pos = part.IndexOf('=');
                if (pos < 0)
                    continue;

                var key = part.Substring(0, pos).Trim();
                var value = part.Substring(pos + 1);

                if (value.Length == 0 && key == "ColumnsSeparator" && index + 1 < parts.Length &&
                    parts[index + 1].Length == 0)
                {
                    value = ";";
                    index++;
                }

                options[key] = value;
            }

            return options;
        }

        /// <summary>
        /// Reads the types of the columns of a CSV file: Name,Price(Float),Date(DateTime).
        /// </summary>
        private void ParseCsvColumns(string columns)
        {
            foreach (var column in columns.Split(','))
            {
                var name = column.Trim();
                var type = typeof(string);
                var pos = name.IndexOf('(');
                if (pos > 0 && name.EndsWith(")"))
                {
                    type = GetCsvColumnType(name.Substring(pos + 1, name.Length - pos - 2));
                    name = name.Substring(0, pos).Trim();
                }

                if (name.Length > 0)
                    columnTypes[name] = type;
            }
        }

        private static Type GetCsvColumnType(string typeName)
        {
            switch (typeName.Trim().ToLowerInvariant())
            {
                case "integer":
                case "int":
                case "int32":
                    return typeof(int);

                case "int64":
                case "long":
                    return typeof(long);

                case "float":
                case "double":
                    return typeof(double);

                case "decimal":
                    return typeof(decimal);

                case "datetime":
                case "date":
                    return typeof(DateTime);

                case "boolean":
                case "bool":
                    return typeof(bool);

                default:
                    return typeof(string);
            }
        }

        /// <summary>
        /// A name of a database that the report does not have yet: a subreport adds its own databases.
        /// </summary>
        private static string CreateDatabaseName(StiReport report, string baseName)
        {
            var name = baseName;
            var index = 1;

            while (report.Dictionary.Databases.Contains(name))
            {
                name = baseName + ++index;
            }

            return name;
        }

        /// <summary>
        /// A database without the connection string cannot connect, and the report would not be printed at all.
        /// The source does not connect on start: the report is printed without the data until the connection
        /// string is set and the connection on start is turned on again.
        /// </summary>
        private void CheckConnectionString(XmlNode baseNode, string encryptedConnection, string connectionString,
            string databaseName, StiDataSource dataSource)
        {
            if (!string.IsNullOrWhiteSpace(connectionString))
                return;

            dataSource.ConnectOnStart = false;

            var reason = encryptedConnection != null
                ? $"is encrypted ({encryptedConnection}) and cannot be read"
                : "is empty";

            ThrowError(null, null, $"{baseNode.Name}: the connection string {reason}. Set the connection string " +
                $"of the database '{databaseName}' and turn on Connect On Start of the data source " +
                $"'{dataSource.Name}'.");
        }

        /// <summary>
        /// Adds the fields the report reads to the data source: a field of the data keeps its name in the
        /// source, a calculated field becomes a calculated column.
        /// </summary>
        private void AddColumns(StiDataSource dataSource, StiReport report)
        {
            // The formulas are converted first: a formula can read a field that no control reads.
            var calcColumns = new List<StiCalcDataColumn>();

            foreach (var calcField in calcFields)
            {
                var name = GetFieldName(calcField.Key);
                var value = ConvertFormula(calcField.Value, report);

                calcColumns.Add(new StiCalcDataColumn(name, calcField.Key, typeof(object), value));
            }

            var xmlPathFields = new List<string>();

            foreach (var field in fields.ToList())
            {
                if (calcFields.ContainsKey(field))
                    continue;

                if (xmlTablePath != null && xmlTablePath.Count > 0 && field.Contains("/"))
                {
                    xmlPathFields.Add(field);
                    continue;
                }

                AddDataColumn(dataSource, field);
            }

            // The columns of the row are added first: a path joins the tables by the columns of the row.
            foreach (var field in xmlPathFields)
            {
                var calcColumn = CreateXmlPathColumn(field, report);
                if (calcColumn != null)
                {
                    calcColumns.Add(calcColumn);
                }
                else
                {
                    ThrowError(null, null, $"The XPath '{field}' of the field is not supported.");
                    AddDataColumn(dataSource, field);
                }
            }

            foreach (var calcColumn in calcColumns)
            {
                dataSource.Columns.Add(calcColumn);
            }
        }

        private void AddDataColumn(StiDataSource dataSource, string field)
        {
            Type type;
            if (!columnTypes.TryGetValue(field, out type))
                type = typeof(object);

            dataSource.Columns.Add(new StiDataColumn(field, fieldNames[field], field, type));
        }
        #endregion

        #region CalculatedFields
        private void ProcessCalculatedFields(XmlNode baseNode)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                if (node.NodeType != XmlNodeType.Element)
                    continue;

                var name = node.Attributes?["Name"]?.Value;
                if (node.Name != "Field" || string.IsNullOrEmpty(name))
                {
                    ThrowError(baseNode.Name, node.Name);
                    continue;
                }

                calcFields[name] = node.Attributes["Formula"]?.Value ?? string.Empty;
                GetFieldName(name);
            }
        }
        #endregion

        #region Parameters
        private void ProcessParameters(XmlNode baseNode, StiReport report)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                switch (node.Name)
                {

                    case "Parameter":
                        ProcessParameter(node, report);
                        break;

                    //case "":
                    //    //ignored or not implemented yet
                    //    break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }
        }

        private void ProcessParameter(XmlNode baseNode, StiReport report)
        {
            string name = null;
            string defaultValue = null;
            string prompt = null;
            var promptUser = false;
            Type type = null;

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "Key":
                        name = node.Value;
                        break;

                    case "DefaultValue":
                        defaultValue = node.Value;
                        break;

                    case "Prompt":
                        prompt = node.Value;
                        break;

                    case "PromptUser":
                        promptUser = IsTrue(node.Value);
                        break;

                    case "DataType":
                        type = GetParameterType(node.Value);
                        break;

                    default:
                        ThrowError(baseNode.Name, node.Name);
                        break;
                }
            }

            if (name != null)
                SetParameter(report, name, type, defaultValue, prompt, promptUser);
        }

        /// <summary>
        /// Replaces the parameters of a query, &lt;%Name|Prompt|DefaultValue|Type|PromptUser%&gt;, by the
        /// variables of the report. A parameter of a subreport takes its value from the field of the main
        /// report with its name: the variable keeps the query valid while it has no value.
        /// </summary>
        private string ConvertSqlParameters(string sql, StiReport report)
        {
            if (string.IsNullOrEmpty(sql) || !sql.Contains("<%"))
                return sql;

            return sqlParameterRegex.Replace(sql, match => ConvertSqlParameter(match, report));
        }

        private string ConvertSqlParameter(Match match, StiReport report)
        {
            var parts = match.Groups["body"].Value.Split('|');
            var name = parts[0].Trim();
            if (name.Length == 0)
                return match.Value;

            var prompt = parts.Length > 1 ? parts[1].Trim() : null;
            var defaultValue = parts.Length > 2 ? parts[2].Trim() : string.Empty;
            var type = parts.Length > 3 ? GetParameterType(parts[3].Trim()) : null;
            var promptUser = parts.Length > 4 && IsTrue(parts[4].Trim());

            var quote = match.Groups["quote"].Value;
            int number;

            // A parameter outside of the quotes is a number as a rule: zero keeps the query valid.
            var isNumber = defaultValue.Length == 0 ||
                int.TryParse(defaultValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out number);

            if (type == null && quote.Length == 0 && isNumber)
            {
                type = typeof(int);
                if (defaultValue.Length == 0)
                    defaultValue = "0";
            }

            if (string.IsNullOrEmpty(prompt))
                prompt = null;

            var isNew = report.Dictionary.Variables[StiNameValidator.CorrectName(name)] == null;
            var variable = SetParameter(report, name, type, defaultValue, prompt, promptUser);

            // A subreport links the parameters of its query to the fields of the main report.
            sqlParameters[variable.Name] = name;
            if (isNew)
                createdVariables.Add(variable.Name);

            return quote + "{" + variable.Name + "}" + quote;
        }

        private StiVariable SetParameter(StiReport report, string name, Type type, string defaultValue, string prompt,
            bool promptUser)
        {
            name = StiNameValidator.CorrectName(name);

            var variable = report.Dictionary.Variables[name];
            if (variable == null)
            {
                variable = new StiVariable("Parameters", name, type ?? typeof(string));
                report.Dictionary.Variables.Add(variable);
            }
            else if (type != null)
            {
                variable.Type = type;
            }

            if (prompt != null)
                variable.Alias = prompt;

            if (promptUser)
                variable.RequestFromUser = true;

            if (defaultValue != null)
                SetParameterValue(variable, defaultValue);

            return variable;
        }

        private static void SetParameterValue(StiVariable variable, string value)
        {
            var culture = CultureInfo.InvariantCulture;
            int intValue;
            DateTime dateValue;

            if (variable.Type == typeof(int) && int.TryParse(value, NumberStyles.Integer, culture, out intValue))
                variable.ValueObject = intValue;

            else if (variable.Type == typeof(DateTime) &&
                DateTime.TryParse(value, culture, DateTimeStyles.None, out dateValue))
                variable.ValueObject = dateValue;

            else if (variable.Type == typeof(bool))
                variable.ValueObject = IsTrue(value);

            else
                variable.Value = value;
        }

        /// <summary>
        /// The type of a parameter: a number of the attribute DataType (0 is a text, 1 is a date, 2 is a boolean)
        /// or a letter of a parameter of a query (S, D, B).
        /// </summary>
        private static Type GetParameterType(string value)
        {
            switch (value.ToUpperInvariant())
            {
                case "1":
                case "D":
                case "DATE":
                    return typeof(DateTime);

                case "2":
                case "B":
                case "BOOLEAN":
                    return typeof(bool);

                case "0":
                case "S":
                case "STRING":
                    return typeof(string);

                default:
                    return null;
            }
        }

        private static bool IsTrue(string value)
        {
            return value == "1" || value.Equals("True", StringComparison.OrdinalIgnoreCase);
        }
        #endregion
    }
}
