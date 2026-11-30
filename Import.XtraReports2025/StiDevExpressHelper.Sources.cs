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
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The kinds of the data sources: the provider of a SQL source, Excel files, federation sources.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Fields
        // the provider of the SQL data source which is read now: "postgres", "mysql", empty for MS SQL
        private string sqlProvider = string.Empty;
        // the federation sources wait for the sources which they are made of
        private List<XmlElement> federationNodes = new List<XmlElement>();
        private static Regex providerRegex = new Regex("XpoProvider=([^;]*)", RegexOptions.Compiled |
            RegexOptions.IgnoreCase);
        #endregion

        #region Methods.Providers
        /// <summary>
        /// Returns the provider of a SQL data source by the key of its connection or by the XpoProvider part
        /// of its connection string. MS SQL, the provider of most of the reports, is an empty string.
        /// </summary>
        private static string GetSqlProvider(XmlNode sqlNode)
        {
            var connectionNode = FindChild(sqlNode, "Connection");
            var key = connectionNode?.Attributes["ProviderKey"]?.Value;

            if (string.IsNullOrEmpty(key))
            {
                var match = providerRegex.Match(connectionNode?.Attributes["ConnectionString"]?.Value ?? string.Empty);
                key = match.Success ? match.Groups[1].Value : string.Empty;
            }

            key = key.ToLowerInvariant();

            if (key.Contains("postgres"))
                return "postgres";

            if (key.Contains("mysql"))
                return "mysql";

            if (key.Contains("oracle"))
                return "oracle";

            if (key.Contains("sqlite"))
                return "sqlite";

            if (key.Contains("firebird"))
                return "firebird";

            if (key.Contains("db2"))
                return "db2";

            if (key.Contains("teradata"))
                return "teradata";

            return string.Empty;
        }

        private StiSqlDatabase CreateSqlDatabase()
        {
            switch (sqlProvider)
            {
                case "postgres":
                    return new StiPostgreSQLDatabase();

                case "mysql":
                    return new StiMySqlDatabase();

                case "oracle":
                    return new StiOracleDatabase();

                case "sqlite":
                    return new StiSQLiteDatabase();

                case "firebird":
                    return new StiFirebirdDatabase();

                case "db2":
                    return new StiDB2Database();

                case "teradata":
                    return new StiTeradataDatabase();

                default:
                    return new StiSqlDatabase();
            }
        }

        private StiSqlSource CreateSqlSource()
        {
            switch (sqlProvider)
            {
                case "postgres":
                    return new StiPostgreSQLSource();

                case "mysql":
                    return new StiMySqlSource();

                case "oracle":
                    return new StiOracleSource();

                case "sqlite":
                    return new StiSQLiteSource();

                case "firebird":
                    return new StiFirebirdSource();

                case "db2":
                    return new StiDB2Source();

                case "teradata":
                    return new StiTeradataSource();

                default:
                    return new StiSqlSource();
            }
        }

        /// <summary>
        /// A query of the query builder is written with the names in square brackets, as MS SQL and SQLite
        /// take them. The other providers get their own quotes. The strings of the query are left as they are.
        /// </summary>
        private string ConvertSqlQuotes(string query)
        {
            if (sqlProvider.Length == 0 || sqlProvider == "sqlite")
                return query;

            var quote = sqlProvider == "mysql" ? '`' : '"';
            var result = new StringBuilder(query.Length);
            var inString = false;

            foreach (var symbol in query)
            {
                if (symbol == '\'')
                    inString = !inString;

                result.Append(!inString && (symbol == '[' || symbol == ']') ? quote : symbol);
            }

            return result.ToString();
        }
        #endregion

        #region Methods.Excel
        private static bool IsExcelFile(string path)
        {
            var extension = string.IsNullOrEmpty(path) ? string.Empty : Path.GetExtension(path).ToLowerInvariant();
            return extension == ".xls" || extension == ".xlsx" || extension == ".xlsm";
        }

        /// <summary>
        /// A sheet of an Excel file: the database is the file, the data source is the sheet with the columns
        /// of the schema of the report.
        /// </summary>
        private void ProcessExcelDataSource(XmlElement rootNode, string reference)
        {
            var name = rootNode.GetAttribute("Name");
            if (string.IsNullOrEmpty(name))
                name = "excelDataSource";

            if (!string.IsNullOrEmpty(reference))
                dataSourceReferenceCollection[reference] = name;

            // the same source comes again with every subreport which uses it
            if (report.Dictionary.DataSources[name] != null)
                return;

            currentDataSourceName = name;

            var optionsNode = FindChild(rootNode, "Options");
            var settingsNode = optionsNode != null ? FindChild(optionsNode, "ImportSettings") : null;
            var sheetName = settingsNode?.Attributes["WorksheetName"]?.Value;

            var database = new StiExcelDatabase("db" + name, rootNode.GetAttribute("FileName"));
            database.Alias = database.Name;
            database.FirstRowIsHeader = optionsNode == null || !IsFalse(optionsNode, "UseFirstRowAsHeader");
            report.Dictionary.Databases.Add(database);

            var nameInSource = string.IsNullOrEmpty(sheetName) ? database.Name : $"{database.Name}.{sheetName}";
            var source = new StiDataTableSource(nameInSource, name, name);
            var schemaNode = FindChild(rootNode, "Schema");

            if (schemaNode != null)
            {
                foreach (XmlNode node in schemaNode.ChildNodes)
                {
                    var columnName = node.Attributes?["Name"]?.Value;
                    if (node.Name != "FieldInfo" || string.IsNullOrEmpty(columnName) || IsFalse(node, "Selected"))
                        continue;

                    var type = Type.GetType(node.Attributes["Type"]?.Value ?? string.Empty) ?? typeof(object);
                    AddColumn(source, node.Attributes["OriginalName"]?.Value ?? columnName, type);
                }
            }

            report.Dictionary.DataSources.Add(source);
        }
        #endregion

        #region Methods.Federation
        // Returns the source of the report for a source of a federation, "sqlDataSource1_Orders" with
        // the member "Orders": its name starts with the name of a data source of the report.
        private string FindFederationSource(string sourceName, string member)
        {
            var dataBaseName = string.Empty;

            foreach (string name in dataSourceReferenceCollection.Values)
            {
                var isOwner = sourceName == name || sourceName.StartsWith(name + "_", StringComparison.Ordinal);
                if (isOwner && name.Length > dataBaseName.Length)
                    dataBaseName = name;
            }

            if (dataBaseName.Length == 0)
                return null;

            var result = dataSourceNameCollection[$"{dataBaseName}.{member}"] as string;
            if (result == null && report.Dictionary.DataSources[dataBaseName] != null)
                result = dataBaseName;

            return result;
        }

        /// <summary>
        /// A query of a federation source which takes the rows of one source is read as that source. A join
        /// or a union of several sources is not imported: the query gives the rows of its first source.
        /// </summary>
        private void ProcessFederations()
        {
            foreach (var rootNode in federationNodes)
            {
                var federationName = rootNode.GetAttribute("Name");
                var members = new Dictionary<string, string>();

                foreach (XmlNode node in rootNode.SelectNodes("Sources/Source"))
                {
                    var sourceName = node.Attributes["SourceName"]?.Value;
                    if (!string.IsNullOrEmpty(sourceName))
                        members[sourceName] = node.Attributes["DataMember"]?.Value ?? string.Empty;
                }

                foreach (XmlNode queryNode in rootNode.SelectNodes("Queries/Query"))
                {
                    var alias = queryNode.Attributes["Alias"]?.Value;
                    var sourceNode = FindChild(queryNode, "Root") ?? queryNode;
                    var sourceName = sourceNode.Attributes["SourceName"]?.Value;
                    string member;

                    if (string.IsNullOrEmpty(alias) || string.IsNullOrEmpty(sourceName))
                        continue;

                    members.TryGetValue(sourceName, out member);
                    var reportSource = FindFederationSource(sourceName, member ?? string.Empty);

                    if (reportSource == null)
                    {
                        errorList.Add($"The source '{sourceName}' of the federation query '{alias}' is not found.");
                        continue;
                    }

                    dataSourceNameCollection[$"{federationName}.{alias}"] = reportSource;

                    if (dataSourceNameCollection[$"{federationName}."] == null)
                        dataSourceNameCollection[$"{federationName}."] = reportSource;

                    if (FindChild(queryNode, "SubNodes") != null)
                    {
                        errorList.Add($"The join of the federation query '{alias}' is not imported, " +
                            $"the query reads '{reportSource}'.");
                    }
                }
            }

            federationNodes.Clear();
        }
        #endregion
    }
}
