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
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using Import.CrystalReports.Formulas;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using RasData = CrystalDecisions.ReportAppServer.DataDefModel;

namespace Import.CrystalReports
{
    /// <summary>
    /// The databases and the SQL of the data sources: SQL Server through OLE DB becomes an MS SQL database, ODBC
    /// becomes an ODBC database, a Command keeps its SQL with the parameters replaced by the variables, and a stored
    /// procedure is called as a stored procedure with its parameters bound to the variables.
    /// </summary>
    public sealed partial class StiCrystalReportsHelper
    {
        #region Consts.Data
        private static readonly string[] SqlServerProviders = { "SQLOLEDB", "SQLNCLI", "MSOLEDBSQL" };

        private static readonly string[] OracleProviders = { "OraOLEDB", "MSDAORA" };

        private static readonly string[] AccessProviders = { "Microsoft.ACE.OLEDB", "Microsoft.Jet.OLEDB" };

        private const string AccessProvider = "Microsoft.ACE.OLEDB.12.0";

        private const string ConnectionAccess = "Access/Excel (DAO)";

        private const string ConnectionOracle = "Oracle";

        private const string ConnectionXBase = "xBase";

        private const string ConnectionXml = "XML";

        private const string ConnectionOdbc = "ODBC (RDO)";

        private const string SqlServerDateFormat = "yyyyMMdd HH:mm:ss";

        private const string SqlDateFormat = "yyyy-MM-dd HH:mm:ss";

        private static readonly Regex CommandParameter =new Regex(@"\{\?([^}]+)\}|[{}]", RegexOptions.Compiled);

        private static readonly Dictionary<string, RasData.CrDateConditionEnum> DatePeriods =
            new Dictionary<string, RasData.CrDateConditionEnum>(StringComparer.OrdinalIgnoreCase)
            {
                { "daily", RasData.CrDateConditionEnum.crDateConditionDaily },
                { "weekly", RasData.CrDateConditionEnum.crDateConditionWeekly },
                { "monthly", RasData.CrDateConditionEnum.crDateConditionMonthly },
                { "quarterly", RasData.CrDateConditionEnum.crDateConditionQuarterly },
                { "semiannually", RasData.CrDateConditionEnum.crDateConditionSemiannually },
                { "annually", RasData.CrDateConditionEnum.crDateConditionAnnually },
                { "by hour", RasData.CrDateConditionEnum.crDateConditionHour }
            };
        #endregion

        #region Fields.Data
        private readonly Dictionary<string, RasData.ISCRTable> rasTables =
            new Dictionary<string, RasData.ISCRTable>(StringComparer.Ordinal);
        private readonly HashSet<StiDataRelation> outerRelations = new HashSet<StiDataRelation>();
        private RasData.ISCRTableLinks rasLinks;
        private RasData.ISCRTableJoins rasJoins;
        private int rasLinkIndex;
        #endregion

        #region Methods.Data
        /// <summary>
        /// Engine.Table.Name is the RAS alias. The same alias (especially Command) can occur in every subreport.
        /// </summary>
        private void InitRasDatabase()
        {
            rasTables.Clear();
            outerRelations.Clear();
            rasLinks = null;
            rasJoins = null;
            rasLinkIndex = 0;
            sqlProjections.Clear();
            projectedColumns.Clear();

            if (rasClient == null)
                return;

            try
            {
                var database = pictureSubreport == null
                    ? rasClient.Database
                    : rasClient.SubreportController.GetSubreportDatabase(pictureSubreport);

                foreach (RasData.ISCRTable table in database.Tables)
                {
                    if (!string.IsNullOrEmpty(table.Alias))
                        rasTables[table.Alias] = table;
                }

                rasLinks = database.TableLinks;
                rasJoins = database.TableJoins;
            }
            catch (Exception ex) when (CanContinue(ex))
            {
                // Engine still exposes the simple links when the optional join metadata is missing.
                warningList.Add(new StiWarning($"Database metadata: {ex.Message}",
                    "Check command text and joins in the imported data sources."));
            }
        }

        private RasData.ISCRTable GetRasTable(Table table)
        {
            rasTables.TryGetValue(table.Name, out var rasTable);
            return rasTable;
        }

        private void AddTableLink(TableLink link, List<StiDataRelation> relations, IStiTreeLog log)
        {
            // Engine.Database.Links wraps the same RAS collection in report order.
            var index = rasLinkIndex++;
            var sourceName = link.SourceTable.Name;
            var targetName = link.DestinationTable.Name;
            var location = $"{sourceName} -> {targetName}";
            var source = htTableNameToDataSource[sourceName] as StiDataSource;
            var target = htTableNameToDataSource[targetName] as StiDataSource;
            var from = link.SourceFields.Cast<DatabaseFieldDefinition>().Select(f => f.Name).ToArray();
            var to = link.DestinationFields.Cast<DatabaseFieldDefinition>().Select(f => f.Name).ToArray();

            if (source == null || target == null || from.Length == 0 || from.Length != to.Length)
            {
                WarnLink(location, "The tables or linked columns are missing");
                return;
            }

            LinkJoinType join;
            var fullOuter = false;
            try
            {
                join = link.JoinType;

                // Engine maps both full outer and advanced joins to Equal in SP41.
                if (join == LinkJoinType.Equal && rasLinks != null && index < rasLinks.Count)
                {
                    var rasLink = rasLinks[index];
                    if (rasLink.SourceTableAlias == sourceName && rasLink.TargetTableAlias == targetName)
                    {
                        if (rasLink.JoinType == RasData.CrTableJoinTypeEnum.crTableJoinTypeAdvance)
                        {
                            WarnLink(location, "An advanced join cannot be reduced to an equality relation");
                            return;
                        }

                        fullOuter = rasLink.JoinType == RasData.CrTableJoinTypeEnum.crTableJoinTypeOuterJoin;
                    }
                }
            }
            catch (Exception)
            {
                WarnLink(location, "The join type is unavailable");
                return;
            }

            var joinName = fullOuter ? "FullOuter" : join.ToString();
            log.WriteNode("Join: ", $"{location} ({joinName})");

            // A DataRelation always compares the two keys for equality.
            if (join != LinkJoinType.Equal && join != LinkJoinType.LeftOuter && join != LinkJoinType.RightOuter)
            {
                WarnLink(location, $"The {join} comparison cannot be represented by an equality relation");
                return;
            }

            rasTables.TryGetValue(sourceName, out var sourceTable);
            rasTables.TryGetValue(targetName, out var targetTable);
            var sourceParent = StiCrystalTableLinks.IsSourceParent(sourceName, from, targetName, to,
                sourceTable?.Name, targetTable?.Name);

            var parent = sourceParent ? source : target;
            var child = sourceParent ? target : source;
            if (HasParent(parent, child, relations))
            {
                WarnLink(location, "The link would create a circular parent path");
                return;
            }

            var parentName = sourceParent ? sourceName : targetName;
            var childName = sourceParent ? targetName : sourceName;

            // StiDictionary resolves these arrays against DataTable.Columns, so keep the original column names.
            var relation = new StiDataRelation
            {
                Alias = $"{childName} to {parentName}",
                ParentSource = parent,
                ParentColumns = sourceParent ? from : to,
                ChildSource = child,
                ChildColumns = sourceParent ? to : from
            };
            relation.Name = CreateRelationName(relation, parentName);
            relation.NameInSource = relation.Name;
            stimulReport.Dictionary.Relations.Add(relation);
            htDataSourceParent[parent] = parent;
            relations.Add(relation);
            log.WriteNode("Data Relation: ", parentName);

            // The engine can skip a DataRelation silently when the key types differ.
            // Keep the original schema because the provider may return different types at runtime.
            for (var k = 0; k < from.Length; k++)
            {
                var left = source.Columns.Cast<StiDataColumn>().FirstOrDefault(c => c.NameInSource == from[k]);
                var right = target.Columns.Cast<StiDataColumn>().FirstOrDefault(c => c.NameInSource == to[k]);
                if (left?.Type == null || right?.Type == null || left.Type == right.Type)
                    continue;

                WarnLink(location, $"The key types differ for {from[k]} ({left.Type.Name}) and " +
                    $"{to[k]} ({right.Type.Name}). The relation requires matching types at runtime");
            }

            if (fullOuter || join != LinkJoinType.Equal)
            {
                outerRelations.Add(relation);

                // The band enumerates child rows. A lookup alone cannot print a parent with no matching child.
                if (fullOuter || sourceParent == (join == LinkJoinType.LeftOuter))
                    WarnLink(location, $"The {joinName} lookup may omit parents without matching child rows");
            }
        }

        private void WarnLink(string location, string message)
        {
            warningList.Add(new StiWarning($"Table link '{location}': {message}",
                "Check the join and the data source of the band."));
        }

        private static bool HasParent(StiDataSource source, StiDataSource ancestor, List<StiDataRelation> relations)
        {
            return source == ancestor || relations.Any(r => r.ChildSource == source &&
                HasParent(r.ParentSource, ancestor, relations));
        }

        // A text driver can store a directory ending in a slash as its server. An empty database name
        // produces an empty element name in an XML report, which cannot be loaded back (G1501).
        private static string GetFileDatabaseName(string serverName, string fallback)
        {
            var name = System.IO.Path.GetFileName(serverName);
            return string.IsNullOrWhiteSpace(name) ? fallback : name.Replace('.', '_');
        }

        private static bool IsSqlServerProvider(string provider)
        {
            return IsProvider(provider, SqlServerProviders);
        }

        /// <summary>
        /// The sources of the tables which Crystal leaves out of its query: a table whose fields the report doesn't
        /// use and which links no used table to the others, so the parents and the children of such tables too.
        /// G1082 links Customer, Orders and Orders_Detail and prints the 2191 orders; the import took Orders_Detail,
        /// the last child, as the main source and printed 3684 rows of details. G1447 reads only a Command, its four
        /// linked tables without fields are left out. The synthetic data of the checks has one row in every table but
        /// the main one, so only the databases showed it. A report which uses no field keeps all the tables.
        /// A table between two tables of the query stays: film_actor links film and actor in the Polish samples
        /// of sakila (G2664, G2637), and without it actor became the main source and printed one row of twelve.
        /// </summary>
        private HashSet<StiDataSource> GetUnusedSources(ReportDocument report, List<StiDataRelation> relations)
        {
            var unused = new HashSet<StiDataSource>();
            var used = new HashSet<StiDataSource>();
            var sources = new List<StiDataSource>();
            foreach (Table table in report.Database.Tables)
            {
                var source = htTableNameToDataSource[table.Name] as StiDataSource;
                if (source == null)
                    continue;

                sources.Add(source);
                if (table.Fields.Cast<DatabaseFieldDefinition>().Any(f => f.UseCount > 0))
                    used.Add(source);
            }

            crossTabDataSource = used.Count == 1 ? used.First() : null;
            if (used.Count == 0)
                return unused;

            IncludeEnforcedTables(used);
            var changed = true;
            while (changed)
            {
                changed = false;
                foreach (var source in sources)
                {
                    if (used.Contains(source) || unused.Contains(source))
                        continue;

                    // A parent of a table which stays in the query links it to the others and stays too
                    if (relations.Any(r => r.ParentSource == source && !unused.Contains(r.ChildSource)))
                        continue;

                    // A child of two tables which stay, like a table of a many-to-many link, joins them; a parent
                    // linked only to this table doesn't count, it would stay just because of it
                    var linked = relations
                        .Where(r => r.ChildSource == source && !unused.Contains(r.ParentSource))
                        .Select(r => r.ParentSource).Distinct()
                        .Count(p => used.Contains(p) || HasOtherLinks(p, source, relations, unused));
                    if (linked > 1)
                        continue;

                    unused.Add(source);
                    changed = true;
                }
            }

            return unused;
        }

        // Enforced From keeps the source when the target is read. Enforced To works the other way.
        // Follow chains before discarding tables with no fields in the layout.
        private void IncludeEnforcedTables(HashSet<StiDataSource> used)
        {
            if (rasJoins == null)
                return;

            bool added;
            do
            {
                added = false;
                foreach (RasData.ISCRTableJoin join in rasJoins)
                {
                    var enforce = join.EnforceJoin;
                    if (enforce == RasData.CrTableJoinEnforcedEnum.crTableJoinEnforcedNotEnforced)
                        continue;

                    var from = htTableNameToDataSource[join.SourceTableAlias] as StiDataSource;
                    var to = htTableNameToDataSource[join.TargetTableAlias] as StiDataSource;
                    if (from == null || to == null)
                        continue;

                    var both = enforce == RasData.CrTableJoinEnforcedEnum.crTableJoinEnforcedBoth;
                    var requireFrom = both || enforce == RasData.CrTableJoinEnforcedEnum.crTableJoinEnforcedFrom;
                    var requireTo = both || enforce == RasData.CrTableJoinEnforcedEnum.crTableJoinEnforcedTo;
                    if (requireFrom && used.Contains(to))
                        added |= used.Add(from);

                    if (requireTo && used.Contains(from))
                        added |= used.Add(to);
                }
            }
            while (added);
        }

        /// <summary>
        /// Whether the source links a table which stays, other than the given one.
        /// </summary>
        private static bool HasOtherLinks(StiDataSource source, StiDataSource other, List<StiDataRelation> relations,
            HashSet<StiDataSource> unused)
        {
            return relations.Any(r =>
                (r.ParentSource == source && r.ChildSource != other && !unused.Contains(r.ChildSource)) ||
                (r.ChildSource == source && r.ParentSource != other && !unused.Contains(r.ParentSource)));
        }

        private static bool IsProvider(string provider, string[] providers)
        {
            return provider != null && providers.Any(p => provider.StartsWith(p, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// The type of a connection as QE_DatabaseType names it. The native drivers of Oracle, DAO, xBase and XML
        /// leave it empty and are known by their library, Oracle, Access and ODBC through OLE DB by the provider.
        /// Such tables could not be identified before: Access through DAO in 182 reports, Oracle in 97, xBase in 25.
        /// </summary>
        private static string GetConnectionType(string library, string type, string provider)
        {
            if (string.Equals(library, "crdb_dao.dll", StringComparison.OrdinalIgnoreCase))
                return ConnectionAccess;

            if (string.Equals(library, "crdb_oracle.dll", StringComparison.OrdinalIgnoreCase))
                return ConnectionOracle;

            if (string.Equals(library, "crdb_p2bxbse.dll", StringComparison.OrdinalIgnoreCase))
                return ConnectionXBase;

            if (string.Equals(library, "crdb_xml.dll", StringComparison.OrdinalIgnoreCase))
                return ConnectionXml;

            // The provider of OLE DB for ODBC: its data source is the DSN
            if (type == "OLE DB (ADO)" && IsProvider(provider, new[] { "MSDASQL" }))
                return ConnectionOdbc;

            if (type == "OLE DB (ADO)" && IsProvider(provider, OracleProviders))
                return ConnectionOracle;

            if (type == "OLE DB (ADO)" && IsProvider(provider, AccessProviders))
                return ConnectionAccess;

            return type;
        }

        /// <summary>
        /// The name of the data which the application gives at run time, null for a table of a database: a DataSet
        /// of ADO.NET without a file is registered by its name, a file of field definitions (TTX) describes the
        /// columns of a table only. Such a table has no database, the report reads the registered data.
        /// </summary>
        private static string GetApplicationDataName(Table table, string library, string type, string server,
            Hashtable logon)
        {
            if (string.Equals(library, "crdb_fielddef.dll", StringComparison.OrdinalIgnoreCase))
                return table.Name;

            if ((type == "ADO.NET" || type == "ADO.NET (XML)") && string.IsNullOrEmpty(logon["File Path"] as string))
                return $"{System.IO.Path.GetFileName(server).Replace('.', '_')}.{table.Name}";

            return null;
        }

        private static string GetOracleConnectionString(string server, string user)
        {
            return $"Data Source={server};User Id={user};Password=;";
        }

        private static string GetAccessConnectionString(string provider, string path, string user)
        {
            if (!IsProvider(provider, AccessProviders))
                provider = AccessProvider;

            var connectionString = $"Provider={provider};Data Source={path};";
            if (!string.IsNullOrEmpty(user))
                connectionString += $"User ID={user};Password=;";

            return connectionString;
        }

        /// <summary>
        /// The connection string of a connection without a DSN, which Crystal keeps whole (SAP Business One:
        /// DRIVER={B1CRHPROXY32};DATABASE=...;SERVERNODE=...), without the password. The logon keeps the current
        /// values of its keys apart, the string may hold the old ones (B0001: DATABASE=SBODEMOUS in the string,
        /// Database=SBODEMODK in the logon), so a key of the logon replaces the key of the same name.
        /// </summary>
        private static string GetOdbcDriverConnectionString(string connectionString, Hashtable logon)
        {
            var parts = new List<string>();
            foreach (var part in connectionString.Split(';'))
            {
                var separator = part.IndexOf('=');
                var key = separator > 0 ? part.Substring(0, separator).Trim() : null;
                if (key == null)
                {
                    parts.Add(part);
                    continue;
                }

                if (key.Equals("PWD", StringComparison.OrdinalIgnoreCase) ||
                    key.Equals("Password", StringComparison.OrdinalIgnoreCase))
                    continue;

                var value = GetLogonValue(logon, key);
                parts.Add(value != null ? $"{key}={value}" : part);
            }

            return string.Join(";", parts);
        }

        /// <summary>
        /// The value of a key of the logon by its name in any case, except the connection string itself.
        /// </summary>
        private static string GetLogonValue(Hashtable logon, string key)
        {
            foreach (DictionaryEntry entry in logon)
            {
                var name = entry.Key as string;
                if (name != "Connection String" && string.Equals(name, key, StringComparison.OrdinalIgnoreCase))
                    return entry.Value as string;
            }

            return null;
        }

        /// <summary>
        /// The connection string of MS SQL: the user of the report, or the integrated security if the report keeps
        /// no user. The password is never saved in a Crystal report.
        /// </summary>
        private static string GetSqlServerConnectionString(string server, string database, Hashtable logon,
            string user)
        {
            var catalog = logon["Initial Catalog"] as string;
            if (string.IsNullOrEmpty(catalog))
                catalog = database;

            var security = string.IsNullOrEmpty(user)
                ? "Integrated Security=True"
                : $"User ID={user};Password=";

            return $"Data Source={server};Initial Catalog={catalog};{security}";
        }

        private static string GetOdbcConnectionString(string server, Hashtable logon, string user)
        {
            var driverConnectionString = logon["Connection String"] as string;
            if (string.IsNullOrEmpty(logon["DSN"] as string) && !string.IsNullOrEmpty(driverConnectionString))
                return GetOdbcDriverConnectionString(driverConnectionString, logon);

            var dsn = logon["DSN"] as string;
            if (string.IsNullOrEmpty(dsn))
                dsn = server;

            var connectionString = $"Dsn={dsn}";
            var database = logon["Database"] as string ?? logon["Initial Catalog"] as string;
            if (!string.IsNullOrEmpty(database))
                connectionString += $";Database={database}";

            if (!string.IsNullOrEmpty(user))
                connectionString += $";Uid={user};Pwd=";

            return connectionString;
        }

        /// <summary>
        /// What a table reads: the SQL of a Command or the table of the database. The tables of the report and of
        /// its subreports with one name and one query are one data source.
        /// </summary>
        private string GetTableQuery(Table table)
        {
            var connection = table.LogOnInfo.ConnectionInfo;
            var command = GetRasTable(table) as RasData.CommandTable;
            var query = command != null ? command.CommandText : table.Location;

            return $"{connection.ServerName}|{connection.DatabaseName}|{query}";
        }

        /// <summary>
        /// Sets the SQL of a data source by the table of the RAS: the text of a Command, the call of a stored procedure
        /// or the selection of a table. It runs after the parameters became the variables of the dictionary.
        /// </summary>
        private void AddSqlCommand(StiSqlSource source, Table table)
        {
            pendingTranslations.Add(() => ApplySqlCommand(source, table));
        }

        private void ApplySqlCommand(StiSqlSource source, Table table)
        {
            var rasTable = GetRasTable(table);

            var command = rasTable as RasData.CommandTable;
            if (command != null)
            {
                var text = command.CommandText ?? string.Empty;
                source.SqlCommand = CommandParameter.Replace(text, match => ReplaceCommandParameter(match, source,
                    isQuoted: match.Index > 0 && text[match.Index - 1] == '\''));
                return;
            }

            var procedure = rasTable as RasData.Procedure;
            if (procedure != null && source.GetType() == typeof(StiSqlSource))
            {
                source.Type = StiSqlSourceType.StoredProcedure;
                source.SqlCommand = GetProcedureName(procedure, table);
                foreach (RasData.ParameterField parameter in procedure.Parameters)
                {
                    source.Parameters.Add(CreateProcedureParameter(parameter));
                }

                return;
            }

            var name = table.Location;
            if (string.IsNullOrEmpty(name))
                name = table.Name;

            tableSources.Add(source);

            var tableName = QuoteSqlName(source, name);
            source.SqlCommand = sqlProjections.TryGetValue(source, out var projections)
                ? $"select crs.*, {string.Join(", ", projections)} from {tableName} crs"
                : $"select * from {tableName}";
        }

        /// <summary>
        /// Crystal sends the record selection to the server, the imported report read the whole table and filtered
        /// the rows by the data band: a report of one user for a week loaded the activity of all the users for all
        /// the time. The part of the selection which has a certain form in SQL is kept for the query of the table;
        /// the filter of the band stays and decides, the query only reads fewer rows.
        /// </summary>
        private void AddSqlSelection(StiDataBand dataBand, string text)
        {
            var source = stimulReport.Dictionary.DataSources[dataBand.DataSourceName] as StiSqlSource;
            if (source == null)
                return;

            var filter = new StiCrystalSqlFilter(resolver, reference => GetSqlColumn(source, reference),
                source.GetType() == typeof(StiSqlSource) ? SqlServerDateFormat : SqlDateFormat);

            // A second selection of one source means two bands, see ApplySqlSelections
            sqlSelections[source] = sqlSelections.ContainsKey(source) ? null : filter.Translate(text);
        }

        /// <summary>
        /// The name of a field in the query of the table of the source. A field of a parent table which is the key
        /// of the link is the same value as the column of the link in this table: {Users.ID} for Activity.UserID.
        /// </summary>
        private string GetSqlColumn(StiSqlSource source, StiCrystalReference reference)
        {
            var columnName = reference.DataSourceName == source.Name ? reference.ColumnName : null;
            if (columnName == null)
            {
                foreach (StiDataRelation relation in stimulReport.Dictionary.Relations)
                {
                    if (relation.ChildSource != source || relation.ParentSource?.Name != reference.DataSourceName ||
                        outerRelations.Contains(relation) || relation.ParentColumns == null ||
                        relation.ChildColumns == null)
                        continue;

                    if (string.IsNullOrEmpty(reference.ColumnName))
                        continue;

                    var parentColumn = relation.ParentSource.Columns[reference.ColumnName];
                    if (parentColumn == null)
                        continue;

                    var index = Array.IndexOf(relation.ParentColumns, parentColumn.NameInSource);
                    if (index >= 0 && index < relation.ChildColumns.Length)
                    {
                        var field = relation.ChildColumns[index];
                        columnName = source.Columns.Cast<StiDataColumn>()
                            .FirstOrDefault(c => c.NameInSource == field)?.Name;
                    }
                }
            }

            var column = columnName != null ? source.Columns[columnName] : null;
            // A projected alias is not yet available in the WHERE clause of this SELECT.
            if (column == null || column is StiCalcDataColumn || projectedColumns.Contains(column) ||
                string.IsNullOrEmpty(column.NameInSource))
                return null;

            return QuoteSqlName(source, column.NameInSource);
        }

        private static bool UsesQuotedNames(StiSqlSource source)
        {
            return source is StiOdbcSource || source is StiOleDbSource || source is StiOracleSource;
        }

        /// <summary>
        /// Adds the kept selections to the queries when all the pages are imported. A source may be read by several
        /// bands with their own selections (the report and its subreports share the tables of one name), by a
        /// chart, or as a parent table of another band; one condition in its query would take rows from the others.
        /// So only a table which a single data band reads gets the condition.
        /// </summary>
        private void ApplySqlSelections()
        {
            foreach (var pair in sqlSelections)
            {
                var source = pair.Key;
                if (pair.Value == null || !tableSources.Contains(source) || !HasSingleConsumer(source))
                    continue;

                source.SqlCommand += " where " + pair.Value;
            }
        }

        private bool HasSingleConsumer(StiSqlSource source)
        {
            var consumers = stimulReport.GetComponents().OfType<IStiDataSource>()
                .Count(c => c.DataSourceName == source.Name);
            if (consumers != 1)
                return false;

            if (stimulReport.Dictionary.Relations.Cast<StiDataRelation>().Any(r => r.ParentSource == source))
                return false;

            return !stimulReport.Dictionary.DataSources.Cast<StiDataSource>()
                .Any(s => s != source && s is StiVirtualSource && ((StiVirtualSource)s).NameInSource == source.Name);
        }

        /// <summary>
        /// A parameter of a Command, {?Name}, becomes the variable of the parameter, which Stimulsoft inserts into
        /// the text of the SQL as Crystal does. Any other brace is a character of the SQL, like the escape of ODBC
        /// {oj ...} (G0146): Stimulsoft would take it for an expression, so it is printed by an expression.
        /// </summary>
        private string ReplaceCommandParameter(Match match, StiSqlSource source, bool isQuoted)
        {
            if (match.Groups[1].Success)
            {
                var variable = FindParameterVariable(match.Groups[1].Value);
                if (variable != null)
                    return GetCommandParameterCode(variable, source, isQuoted);

                warningList.Add(StiWarning.GetWarningFormula("SQL", $"Unknown parameter {match.Value}"));
            }

            return EscapeBraces(match.Value);
        }

        /// <summary>
        /// Crystal writes a date parameter into the SQL as a literal of a date and a multi-value parameter as the
        /// list of its values. Stimulsoft inserts the text of the value: a date came in the format of the culture
        /// without quotes, "30.11.2026 00:00:00", and the query failed with a syntax error. So a date is formatted
        /// and quoted, and a list is joined by ToQueryString. A parameter which the author of the SQL has quoted
        /// stays as it is, it is a text for Crystal too.
        /// </summary>
        private string GetCommandParameterCode(string variableName, StiSqlSource source, bool isQuoted)
        {
            if (isQuoted)
                return "{" + variableName + "}";

            var type = stimulReport.Dictionary.Variables[variableName]?.Type;
            if (type == typeof(DateTime))
            {
                // SQL Server reads a date with dashes by the language of the login, without them always as ymd
                var format = source.GetType() == typeof(StiSqlSource) ? SqlServerDateFormat : SqlDateFormat;
                return "'{" + variableName + ".ToString(\"" + format + "\")}'";
            }

            if (type == typeof(StringList))
                return "{" + variableName + ".ToQueryString(\"'\")}";

            if (type != null && typeof(IStiList).IsAssignableFrom(type))
                return "{" + variableName + ".ToQueryString()}";

            return "{" + variableName + "}";
        }

        /// <summary>
        /// Finds the variable of a parameter by its name; the names of Crystal are case insensitive, a Command
        /// may write {?@lcWoNo} for the parameter @lcWono and {?SampleID} for the parameter @SampleID (G0589).
        /// </summary>
        private string FindParameterVariable(string parameter)
        {
            // A linked subreport parameter may already have given up its variable to the main report (G1427).
            var name = FindParameterName(parameter);
            return name != null && linkedParameterSources.TryGetValue(name, out var source) ? source : name;
        }

        private string FindParameterName(string parameter)
        {
            var key = "?" + parameter;
            foreach (DictionaryEntry entry in htVariableConversion)
            {
                if (string.Equals((string)entry.Key, key, StringComparison.OrdinalIgnoreCase))
                    return (string)entry.Value;
            }

            var name = parameter.TrimStart('@');
            foreach (DictionaryEntry entry in htVariableConversion)
            {
                var entryKey = (string)entry.Key;
                if (entryKey.StartsWith("?") &&
                    string.Equals(entryKey.Substring(1).TrimStart('@'), name, StringComparison.OrdinalIgnoreCase))
                {
                    return (string)entry.Value;
                }
            }

            return null;
        }

        /// <summary>
        /// The name of a stored procedure without the number of the version, like dbo.rptOrders;1.
        /// </summary>
        private static string GetProcedureName(RasData.Procedure procedure, Table table)
        {
            var name = procedure.QualifiedName;
            if (string.IsNullOrEmpty(name))
                name = table.Location;

            var versionIndex = name.IndexOf(';');
            return versionIndex > 0 ? name.Substring(0, versionIndex) : name;
        }

        private StiDataParameter CreateProcedureParameter(RasData.ParameterField parameter)
        {
            var name = parameter.Name.StartsWith("@") ? parameter.Name : "@" + parameter.Name;
            var variable = FindParameterVariable(parameter.Name) ?? FindParameterVariable(name) ?? ReplaceSymbols(name);

            return new StiDataParameter(name, variable, (int)GetSqlDbType(parameter.Type), 0);
        }

        private static SqlDbType GetSqlDbType(RasData.CrFieldValueTypeEnum type)
        {
            switch (type)
            {
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeBooleanField:
                    return SqlDbType.Bit;

                case RasData.CrFieldValueTypeEnum.crFieldValueTypeCurrencyField:
                    return SqlDbType.Money;

                case RasData.CrFieldValueTypeEnum.crFieldValueTypeDateField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeDateTimeField:
                    return SqlDbType.DateTime;

                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt8sField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt8uField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt16sField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt16uField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt32sField:
                case RasData.CrFieldValueTypeEnum.crFieldValueTypeInt32uField:
                    return SqlDbType.Int;

                case RasData.CrFieldValueTypeEnum.crFieldValueTypeNumberField:
                    return SqlDbType.Float;

                default:
                    return SqlDbType.NVarChar;
            }
        }

        /// <summary>
        /// The order of a group and the period of a group on a date: the sort of the group gives the direction
        /// (the original order of Crystal is no sorting), the date condition of the group turns the date into
        /// the start of its period, so all the dates of a month, a week and so on make one group.
        /// </summary>
        private void ApplyGroupOptions(StiGroupHeaderBand band, ReportDocument report, int index)
        {
            if (index >= report.DataDefinition.Groups.Count)
                return;

            var group = report.DataDefinition.Groups[index];
            band.SortDirection = GetGroupSortDirection(report, group);
            AddGroupSummarySort(band, report, group);

            var groups = rasDataDefinition?.Groups;
            if (groups == null || index >= groups.Count)
                return;

            var groupOptions = groups[index].Options;
            var options = groupOptions as RasData.DateGroupOptions;
            var condition = band.Condition.Value;
            if (condition == null || !condition.StartsWith("{") || !condition.EndsWith("}"))
                return;

            var specified = groupOptions as RasData.SpecifiedGroupOptions;
            if (specified != null)
            {
                ApplySpecifiedOrder(band, specified, condition.Substring(1, condition.Length - 2),
                    group.ConditionField?.FormulaName?.Trim('{', '}'));
                return;
            }

            if (options == null)
                return;

            var date = condition.Substring(1, condition.Length - 2);
            var period = GetDatePeriod(date, options.DateCondition);
            if (period == null)
            {
                warningList.Add(StiWarning.GetWarningFormula(band.Name, $"The date group {options.DateCondition} " +
                    "is not supported"));
                return;
            }

            band.Condition.Value = "{" + period + "}";
        }

        /// <summary>
        /// A group in a specified order: every named group has a condition, a formula of Crystal, and the other
        /// values are merged into one group, kept in their own groups or discarded. The condition of the band numbers
        /// the named groups, so they keep their order and the others go last; GroupName prints the names. G0678,
        /// G2591 and others printed the values of the field instead of "Less than 30 days", "0..7" and "Others".
        /// </summary>
        private void ApplySpecifiedOrder(StiGroupHeaderBand band, RasData.SpecifiedGroupOptions options,
            string value, string field)
        {
            var conditions = new List<string>();
            var names = new List<string>();
            foreach (RasData.ISCRFilter filter in options.SpecifiedValueFilters)
            {
                var expression = TranslateFormula(filter.FreeEditingText, band.Name);
                if (expression == null)
                    return;

                if (expression.Type != typeof(bool))
                {
                    warningList.Add(StiWarning.GetWarningFormula(band.Name,
                        $"The condition of the group '{filter.Name}' is not boolean"));
                    return;
                }

                conditions.Add(expression.Code);
                names.Add(filter.Name);
            }

            var unspecified = options.UnspecifiedValuesType;
            var others = unspecified == RasData.CrUnspecifiedValuesTypeEnum.crUnspecifiedValuesTypeSeparateValues;
            if (unspecified == RasData.CrUnspecifiedValuesTypeEnum.crUnspecifiedValuesTypeDiscardValues)
            {
                warningList.Add(StiWarning.GetWarningFormula(band.Name,
                    "The values out of the specified groups are not discarded, they make one group"));
            }

            // The interpretation mode doesn't concatenate a string with a number, ToString works in both modes
            var key = others ? $"\"999\" + ({value}).ToString()" : "\"999\"";
            var name = others ? $"({value}).ToString()" : ToStringLiteral(options.UnspecifiedValuesName ?? string.Empty);
            for (var index = conditions.Count - 1; index >= 0; index--)
            {
                var number = index.ToString("D3", CultureInfo.InvariantCulture);
                // The parser of the interpretation needs the parentheses around a nested conditional
                key = $"({conditions[index]}) ? \"{number}\" : ({key})";
                name = $"({conditions[index]}) ? {ToStringLiteral(names[index])} : ({name})";
            }

            band.Condition.Value = "{" + key + "}";
            band.SortDirection = StiGroupSortDirection.Ascending;

            if (field != null)
                specifiedGroupNames[field] = name;
        }

        private static string ToStringLiteral(string text)
        {
            return "\"" + text.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
        }

        private static StiGroupSortDirection GetGroupSortDirection(ReportDocument report,
            CrystalDecisions.CrystalReports.Engine.Group group)
        {
            var field = group.ConditionField?.FormulaName;
            foreach (SortField sort in report.DataDefinition.SortFields)
            {
                if (sort.SortType != SortFieldType.GroupSortField || sort.Field?.FormulaName != field)
                    continue;

                switch (sort.SortDirection)
                {
                    case SortDirection.DescendingOrder:
                        return StiGroupSortDirection.Descending;

                    case SortDirection.AscendingOrder:
                        return StiGroupSortDirection.Ascending;

                    default:
                        return StiGroupSortDirection.None;
                }
            }

            return StiGroupSortDirection.Ascending;
        }

        /// <summary>
        /// The Group Sort Expert of Crystal orders the groups by a summary, Sum ({Orders.Amount}, {Customer.Name}),
        /// and Top N or Bottom N keeps the first N of them. The sort was not read: a list of the top customers
        /// printed all the customers by the alphabet. The group band gets the sort by the summary; the summary
        /// is translated later, with the other formulas.
        /// </summary>
        private void AddGroupSummarySort(StiGroupHeaderBand band, ReportDocument report,
            CrystalDecisions.CrystalReports.Engine.Group group)
        {
            var field = group.ConditionField?.FormulaName;
            foreach (SortField sort in report.DataDefinition.SortFields)
            {
                var summary = sort.Field as SummaryFieldDefinition;
                if (sort.SortType != SortFieldType.GroupSortField || summary == null ||
                    summary.Group?.ConditionField?.FormulaName != field)
                    continue;

                var isTop = sort.SortDirection == SortDirection.TopNOrder;
                var isBottom = sort.SortDirection == SortDirection.BottomNOrder;
                if (!isTop && !isBottom && sort.SortDirection != SortDirection.DescendingOrder &&
                    sort.SortDirection != SortDirection.AscendingOrder)
                    return;

                var direction = isTop || sort.SortDirection == SortDirection.DescendingOrder
                    ? StiGroupSortDirection.Descending
                    : StiGroupSortDirection.Ascending;

                var topSort = sort as TopBottomNSortField;
                var count = (isTop || isBottom) && topSort != null ? topSort.NumberOfTopOrBottomNGroups : 0;
                var discardOthers = topSort != null && topSort.EnableDiscardOtherGroups;
                var operation = summary.Operation;
                var value = summary.SummarizedField?.FormulaName;

                pendingTranslations.Add(() =>
                {
                    if (!ApplyGroupSummarySort(band, operation, value, direction) || count <= 0)
                        return;

                    ApplyGroupLimit(band, count);
                    if (!discardOthers)
                    {
                        warningList.Add(StiWarning.GetWarningFormula(band.Name,
                            $"The groups after the first {count} are hidden, their common group of the others " +
                            "is not printed"));
                    }
                });

                return;
            }
        }

        private bool ApplyGroupSummarySort(StiGroupHeaderBand band, SummaryOperation operation, string value,
            StiGroupSortDirection direction)
        {
            var expression = TranslateFormula(value, band.Name, allowSummaries: false);
            if (expression == null)
                return false;

            var type = GetGroupSummaryType(operation, expression.Type);
            if (type == null)
            {
                warningList.Add(StiWarning.GetWarningFormula(band.Name,
                    $"The sort of the groups by the summary {operation} is not supported"));
                return false;
            }

            band.SummaryType = type.Value;
            band.SummaryExpression.Value = "{" + expression.Code + "}";
            band.SummarySortDirection = direction;
            return true;
        }

        private static StiGroupSummaryType? GetGroupSummaryType(SummaryOperation operation, Type type)
        {
            var isDate = type == typeof(DateTime);
            switch (operation)
            {
                case SummaryOperation.Sum:
                    return isDate ? (StiGroupSummaryType?)null : StiGroupSummaryType.Sum;

                case SummaryOperation.Average:
                    return isDate ? StiGroupSummaryType.AvgDate : StiGroupSummaryType.Avg;

                case SummaryOperation.Maximum:
                    return isDate ? StiGroupSummaryType.MaxDate : StiGroupSummaryType.Max;

                case SummaryOperation.Minimum:
                    return isDate ? StiGroupSummaryType.MinDate : StiGroupSummaryType.Min;

                case SummaryOperation.Count:
                    return StiGroupSummaryType.Count;

                case SummaryOperation.DistinctCount:
                    return StiGroupSummaryType.CountDistinct;

                case SummaryOperation.Median:
                    return isDate ? (StiGroupSummaryType?)null : StiGroupSummaryType.Median;

                case SummaryOperation.Mode:
                    return isDate ? (StiGroupSummaryType?)null : StiGroupSummaryType.Mode;

                default:
                    return null;
            }
        }

        /// <summary>
        /// Top N: the engine has no limit of the groups, so the bands of a group after the first N are disabled by
        /// a condition on the line of the group: its header, the bands of the nested groups, the details and its
        /// footer. The line of a nested group counts through the whole report, and Crystal takes N groups in every
        /// parent group, so a condition of the parent header remembers the line where its nested groups start.
        /// The hidden records still come into the grand totals, as in Crystal.
        /// </summary>
        private void ApplyGroupLimit(StiGroupHeaderBand band, int count)
        {
            var bands = band.Page.Components.OfType<StiBand>().ToList();
            var headers = bands.OfType<StiGroupHeaderBand>().ToList();
            var footers = bands.OfType<StiGroupFooterBand>().ToList();
            var level = headers.IndexOf(band);
            if (level < 0)
                return;

            var line = band.Name + ".Line";
            if (level > 0)
            {
                var start = new StiVariable(CrystalVariablesCategory)
                {
                    Name = CreateMemberName(band.Name + "Start"),
                    Type = typeof(int),
                    ReadOnly = false,
                    InitBy = StiVariableInitBy.Value,
                    Value = "1"
                };
                start.Alias = start.Name;
                stimulReport.Dictionary.Variables.Add(start);

                // The assignment is the whole point, the condition itself is never true
                AddGroupLimitCondition(headers[level - 1], $"({start.Name} = {line}) < 0");
                line = $"{line} - {start.Name} + 1";
            }

            var condition = $"{line} > {count.ToString(CultureInfo.InvariantCulture)}";
            var first = bands.IndexOf(band);
            var footerCount = footers.Count == headers.Count ? headers.Count - level : 0;
            var last = footerCount > 0 ? bands.IndexOf(footers[footerCount - 1]) : bands.Count - 1;
            for (var index = first; index <= last; index++)
            {
                var current = bands[index];
                var isGroupBand = current is StiGroupHeaderBand || current is StiGroupFooterBand ||
                    current is StiChildBand;
                var dataBand = current as StiDataBand;
                if (!isGroupBand && dataBand == null)
                    continue;

                AddGroupLimitCondition(current, condition);
                if (dataBand != null)
                    dataBand.CalcInvisible = true;
            }
        }

        private static void AddGroupLimitCondition(StiBand band, string expression)
        {
            band.Conditions.Add(new StiCondition
            {
                Item = StiFilterItem.Expression,
                Expression = expression,
                Enabled = false,
                Permissions = StiConditionPermissions.None
            });
        }

        /// <summary>
        /// The start of the period of a date: a week starts on Sunday as in Crystal, it is counted from the Sunday
        /// of 7 January 1900 without the enumeration DayOfWeek, which the interpretation mode can't cast.
        /// </summary>
        private static string GetDatePeriod(string date, RasData.CrDateConditionEnum condition)
        {
            switch (condition)
            {
                case RasData.CrDateConditionEnum.crDateConditionDaily:
                    return $"{date}.Date";

                case RasData.CrDateConditionEnum.crDateConditionWeekly:
                    return $"{date}.Date.AddDays(-(({date}.Date - DateSerial(1900, 1, 7)).Days % 7))";

                case RasData.CrDateConditionEnum.crDateConditionMonthly:
                    return $"DateSerial({date}.Year, {date}.Month, 1)";

                case RasData.CrDateConditionEnum.crDateConditionQuarterly:
                    return $"DateSerial({date}.Year, ({date}.Month - 1) / 3 * 3 + 1, 1)";

                case RasData.CrDateConditionEnum.crDateConditionSemiannually:
                    return $"DateSerial({date}.Year, ({date}.Month - 1) / 6 * 6 + 1, 1)";

                case RasData.CrDateConditionEnum.crDateConditionAnnually:
                    return $"DateSerial({date}.Year, 1, 1)";

                case RasData.CrDateConditionEnum.crDateConditionHour:
                    return $"{date}.Date.AddHours({date}.Hour)";

                default:
                    return null;
            }
        }

        /// <summary>
        /// The date condition of a group name like GroupName ({Orders.Date}, "monthly"), null for a group name
        /// without a period.
        /// </summary>
        private static RasData.CrDateConditionEnum? GetGroupNameCondition(string groupName)
        {
            var match = Regex.Match(groupName ?? string.Empty, @",\s*""([^""]+)""\s*\)\s*$");
            if (!match.Success)
                return null;

            RasData.CrDateConditionEnum condition;
            if (!DatePeriods.TryGetValue(match.Groups[1].Value, out condition))
                return null;

            return condition;
        }

        /// <summary>
        /// The period of a group by a date as the formulas of Crystal name it, like "monthly"; null for a group
        /// without a period or with a period which the import doesn't support.
        /// </summary>
        private static string GetGroupPeriod(CrystalDecisions.CrystalReports.Engine.Group group)
        {
            // Engine exposes the actual group of the summary even if the same date is grouped twice.
            if (!(group?.GroupOptions is DateTimeGroupOptions options))
                return null;

            var condition = (RasData.CrDateConditionEnum)options.DateTimeCondition;
            return DatePeriods.FirstOrDefault(p => p.Value == condition).Key;
        }

        /// <summary>
        /// The prompt and the default values of a parameter: the prompt becomes the description of the variable,
        /// several default values become the list of the dialog, the first one becomes the value of the variable.
        /// Only strings and numbers are taken: the variable checks its value, a date in a wrong format would stop
        /// the import.
        /// </summary>
        private static void ApplyParameterValues(StiVariable variable, ParameterFieldDefinition parameter)
        {
            if (!string.IsNullOrWhiteSpace(parameter.PromptText))
                variable.Description = parameter.PromptText;

            var isText = variable.Type == typeof(string) || variable.Type == typeof(StringList);
            var isNumber = variable.Type == typeof(double) || variable.Type == typeof(DoubleList) ||
                variable.Type == typeof(decimal) || variable.Type == typeof(DecimalList);
            if (!isText && !isNumber)
                return;

            var keys = new List<string>();
            var labels = new List<string>();
            foreach (var value in parameter.DefaultValues.OfType<ParameterDiscreteValue>())
            {
                if (value.Value == null)
                    continue;

                keys.Add(System.Convert.ToString(value.Value, CultureInfo.InvariantCulture));
                labels.Add(value.Description ?? string.Empty);
            }

            if (keys.Count == 0)
                return;

            if (keys.Count > 1)
            {
                variable.DialogInfo.ItemsInitializationType = StiItemsInitializationType.Items;
                variable.DialogInfo.Keys = keys.ToArray();
                variable.DialogInfo.Values = labels.ToArray();
                variable.DialogInfo.AllowUserValues = parameter.EnableAllowEditingDefaultValue;
            }

            if (variable.Type == typeof(string) || variable.Type == typeof(double) || variable.Type == typeof(decimal))
                variable.Value = keys[0];
        }

        #endregion
    }
}
