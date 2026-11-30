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

using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The JSON data sources, the calculated fields and the translation of the expressions.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Consts
        private const string JsonKeyColumn = "relationId";
        // marks a field which is already a reference to a column of the report
        private const string MasterFieldPrefix = "#";
        #endregion

        #region Fields
        // "Source.Property" of a nested object -> the relation to the source of the objects, and this source
        private Dictionary<string, string> objectRelations = new Dictionary<string, string>();
        private Dictionary<string, string> objectSources = new Dictionary<string, string>();
        // "Master>Detail" -> the relation between the sources of a nested array
        private Dictionary<string, string> arrayRelations = new Dictionary<string, string>();
        private Dictionary<string, string> sourceParents = new Dictionary<string, string>();
        // "Master.Relation" -> the detail source of a relation of a SQL data source
        private Dictionary<string, string> relationDetails = new Dictionary<string, string>();
        // the sources without a schema: the report is the only place which says what columns they have
        private HashSet<string> openSources = new HashSet<string>();
        private HashSet<StiText> translatedTexts = new HashSet<StiText>();
        // the parameters which have many values: the variables of them are lists
        private HashSet<string> listParameters = new HashSet<string>();
        // The parameters of a subreport which the main report binds to its fields and parameters: the name
        // of a parameter -> the reference to its value. The second one is of the subreport which is read now.
        private Dictionary<StiSubReport, Dictionary<string, string>> subreportParameters =
            new Dictionary<StiSubReport, Dictionary<string, string>>();
        private Dictionary<string, string> parameterAliases;
        private List<string> jsonTables;
        private bool jsonHasRootTable;
        private bool allowNewColumns = true;
        private StiDataBand masterBand;
        private StiDataBand levelBand;
        private static Regex embeddedFieldRegex = new Regex(@"\[([^\[\]{}]+)\]", RegexOptions.Compiled);
        // "[][[OrderID] == [^.OrderID]]": the rows of the collection which have the key of the current row
        private static Regex outerKeyFilterRegex = new Regex(
            @"\[\]\[\s*(?:\[(?<key>\w+)\]\s*==?\s*\[\^\.\k<key>\]|\[\^\.(?<key>\w+)\]\s*==?\s*\[\k<key>\])\s*\]",
            RegexOptions.Compiled);
        // "Reverse(Substring(Reverse(phone), 0, 4))": the last characters of a string
        private static Regex lastCharactersRegex = new Regex(
            @"Reverse\(\s*Substring\(\s*Reverse\((?<text>[^()]+)\)\s*,\s*0\s*,\s*(?<count>\d+)\s*\)\s*\)",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static Regex commentRegex = new Regex(@"/\*.*?(\*/|$)", RegexOptions.Compiled | RegexOptions.Singleline);
        #endregion

        #region Methods.Names
        private static string CorrectName(string name)
        {
            var builder = new StringBuilder();

            foreach (var symbol in name ?? string.Empty)
            {
                builder.Append(char.IsLetterOrDigit(symbol) || symbol == '_' ? symbol : '_');
            }

            if (builder.Length > 0 && char.IsDigit(builder[0]))
                builder.Insert(0, '_');

            return builder.ToString();
        }

        private string GetFreeDataSourceName(string baseName)
        {
            baseName = CorrectName(baseName);
            if (baseName.Length == 0)
                baseName = "DataSource";

            var name = baseName;
            var index = 2;

            while (report.Dictionary.DataSources[name] != null)
            {
                name = $"{baseName}{index}";
                index++;
            }
            return name;
        }

        private string GetFreeRelationName(string baseName)
        {
            baseName = CorrectName(baseName);
            if (baseName.Length == 0)
                baseName = "Relation";

            var name = baseName;
            var index = 2;

            while (report.Dictionary.Relations[name] != null)
            {
                name = $"{baseName}{index}";
                index++;
            }
            return name;
        }

        private static StiDataColumn FindColumn(StiDataSource source, string name)
        {
            foreach (StiDataColumn column in source.Columns)
            {
                if (string.Equals(column.NameInSource, name, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(column.Name, name, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(column.Alias, name, StringComparison.OrdinalIgnoreCase))
                {
                    return column;
                }
            }
            return null;
        }

        private static string GetFreeColumnName(StiDataSource source, string nameInSource)
        {
            var baseName = CorrectName(nameInSource);
            if (baseName.Length == 0)
                baseName = "Column";

            var name = baseName;
            var index = 2;

            while (source.Columns[name] != null)
            {
                name = $"{baseName}{index}";
                index++;
            }
            return name;
        }

        private static StiDataColumn AddColumn(StiDataSource source, string nameInSource, Type type)
        {
            var column = FindColumn(source, nameInSource);
            if (column != null)
                return column;

            column = new StiDataColumn(nameInSource, GetFreeColumnName(source, nameInSource), nameInSource, type);
            source.Columns.Add(column);

            return column;
        }
        #endregion

        #region Methods.Json
        private void ProcessJsonDataSource(XmlElement rootNode, StiReport report, string reference)
        {
            var name = rootNode.GetAttribute("Name");
            if (string.IsNullOrEmpty(name))
                name = "jsonDataSource";

            if (!string.IsNullOrEmpty(reference))
                dataSourceReferenceCollection[reference] = name;

            // the same source comes again with every subreport which uses it
            if (report.Dictionary.Databases[name] != null)
                return;

            currentDataSourceName = name;
            XmlNode schemaNode = null;
            var path = string.Empty;
            var hasData = false;

            foreach (XmlNode node in rootNode.ChildNodes)
            {
                switch (node.Name)
                {
                    case "Source":
                        var json = node.Attributes["Json"]?.Value;
                        if (json != null)
                        {
                            // the data of the report go to its resource as they are
                            var content = Encoding.UTF8.GetBytes(json);
                            report.Dictionary.Resources.Add(new StiResource(name, StiResourceType.Json, content));
                            path = "resource://" + name;
                            hasData = true;
                        }
                        else
                        {
                            path = node.Attributes["Uri"]?.Value ?? string.Empty;
                        }
                        break;

                    case "Schema":
                        schemaNode = node.SelectSingleNode("Node");
                        break;
                }
            }

            var database = new StiJsonDatabase(name, path);
            database.CastToColumnType = StiColumnTypeProcessing.CastToColumnType;
            report.Dictionary.Databases.Add(database);

            if (schemaNode == null)
                return;

            var pathNames = new List<string>();
            var rootElement = rootNode.GetAttribute("RootElement");
            if (!string.IsNullOrEmpty(rootElement))
                pathNames.AddRange(rootElement.Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries));

            jsonTables = hasData ? GetJsonTables(database) : null;
            jsonHasRootTable = pathNames.Count == 0 && HasJsonRootTable(schemaNode);

            AddJsonSource(schemaNode, name, pathNames, string.Empty, parentSource: null);
        }

        // The JSON database makes the table "root" of an array and of an object with plain properties; an object
        // which has only arrays and objects gives a table for each of them, named after the property.
        private static bool HasJsonRootTable(XmlNode rootNode)
        {
            if (rootNode.Attributes["NodeType"]?.Value == "Array")
                return true;

            foreach (XmlNode node in rootNode.ChildNodes)
            {
                var nodeType = node.Attributes?["NodeType"]?.Value;
                if (node.Name == "Node" && nodeType != "Array" && nodeType != "Object")
                    return true;
            }
            return false;
        }

        private List<string> GetJsonTables(StiJsonDatabase database)
        {
            try
            {
                var information = database.GetDatabaseInformation(report);
                if (information == null)
                    return null;

                var tables = new List<string>();

                foreach (DataTable table in information.Tables)
                {
                    tables.Add(table.TableName);
                }
                return tables;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private string GetJsonTable(List<string> pathNames)
        {
            var joined = string.Join("_", pathNames);
            var withRoot = pathNames.Count == 0 ? "root" : "root_" + joined;
            var first = jsonHasRootTable || pathNames.Count == 0 ? withRoot : joined;
            var second = first == withRoot ? joined : withRoot;

            if (jsonTables != null)
            {
                if (jsonTables.Contains(first))
                    return first;

                if (second.Length > 0 && jsonTables.Contains(second))
                    return second;
            }

            // an object without plain properties has no table of its own
            if (pathNames.Count == 0 && !jsonHasRootTable)
                return null;

            return first;
        }

        private static Type GetJsonType(string typeName)
        {
            if (string.IsNullOrEmpty(typeName))
                return typeof(object);

            var isNullable = typeName.StartsWith("System.Nullable`1[", StringComparison.Ordinal);
            if (isNullable)
                typeName = typeName.Substring(18).TrimEnd(']');

            var type = Type.GetType(typeName);
            if (type == null)
                return typeof(object);

            return isNullable && type.IsValueType ? typeof(Nullable<>).MakeGenericType(type) : type;
        }

        private StiDataSource AddJsonSource(XmlNode node, string dataBaseName, List<string> pathNames, string memberPath,
            StiDataSource parentSource)
        {
            StiDataSource source = null;
            var table = GetJsonTable(pathNames);

            if (table != null)
            {
                var baseName = memberPath.Length == 0 ? dataBaseName : $"{dataBaseName}_{memberPath}";
                var name = GetFreeDataSourceName(baseName);

                source = new StiDataTableSource($"{dataBaseName}.{table}", name, name);
                report.Dictionary.DataSources.Add(source);
                dataSourceNameCollection[$"{dataBaseName}.{memberPath}"] = name;

                if (parentSource != null)
                    sourceParents[name] = parentSource.Name;
            }

            foreach (XmlNode child in node.ChildNodes)
            {
                var childName = child.Attributes?["Name"]?.Value;
                var isSelected = child.Attributes?["Selected"]?.Value != "false";
                if (child.Name != "Node" || string.IsNullOrEmpty(childName) || !isSelected)
                    continue;

                var nodeType = child.Attributes["NodeType"]?.Value;
                if (nodeType != "Array" && nodeType != "Object")
                {
                    if (source != null)
                        AddColumn(source, childName, GetJsonType(child.Attributes["Type"]?.Value));

                    continue;
                }

                var childPath = new List<string>(pathNames);
                childPath.Add(childName);
                var childMember = memberPath.Length == 0 ? childName : $"{memberPath}.{childName}";
                var isArray = nodeType == "Array";
                var childSource = AddJsonSource(child, dataBaseName, childPath, childMember, isArray ? source : null);

                if (source == null || childSource == null)
                    continue;

                // The database writes the key of a nested array or object to the row which holds it,
                // the rows of the nested table have the same key.
                var keyColumn = AddColumn(source, childName, typeof(string));
                keyColumn.Type = typeof(string);
                var idColumn = AddColumn(childSource, JsonKeyColumn, typeof(string));
                var relationName = GetFreeRelationName(childName);

                if (isArray)
                {
                    report.Dictionary.Relations.Add(new StiDataRelation(relationName, relationName, relationName, source,
                        childSource, new[] { keyColumn.Name }, new[] { idColumn.Name }));
                    arrayRelations[$"{source.Name}>{childSource.Name}"] = relationName;
                }
                else
                {
                    // a field of the object is read through the relation, so the object is the parent of its row
                    report.Dictionary.Relations.Add(new StiDataRelation(relationName, relationName, relationName,
                        childSource, source, new[] { idColumn.Name }, new[] { keyColumn.Name }));
                    objectRelations[$"{source.Name}.{childName}"] = relationName;
                    objectSources[$"{source.Name}.{childName}"] = childSource.Name;
                }
            }
            return source;
        }
        #endregion

        #region Methods.Parameters
        // The type of a parameter is a reference to an object of the storage: Type="#Ref-3" -> Content="System.Int32".
        private static Type GetParameterType(XmlNode node)
        {
            var typeName = node.Attributes["Type"]?.Value;
            if (string.IsNullOrEmpty(typeName))
                return typeof(string);

            if (typeName.StartsWith("#Ref-", StringComparison.Ordinal))
            {
                var path = $"//ObjectStorage/*[@Ref='{typeName.Substring(5)}']";
                var storageItem = node.OwnerDocument.SelectSingleNode(path);
                typeName = storageItem?.Attributes["Content"]?.Value ?? string.Empty;
            }

            var type = Type.GetType(typeName) ?? Type.GetType("System." + typeName);

            // a type of the application (an enumeration, an object) is unknown to the report
            return type != null && (type.IsPrimitive || type == typeof(decimal) || type == typeof(DateTime)
                || type == typeof(Guid)) ? type : typeof(string);
        }

        /// <summary>
        /// Returns the type of a variable for a parameter with many values: a list of the values of its type.
        /// </summary>
        private static Type GetListType(Type type)
        {
            if (type == typeof(int) || type == typeof(short) || type == typeof(byte))
                return typeof(IntList);

            if (type == typeof(long))
                return typeof(LongList);

            if (type == typeof(decimal))
                return typeof(DecimalList);

            if (type == typeof(double) || type == typeof(float))
                return typeof(DoubleList);

            if (type == typeof(DateTime))
                return typeof(DateTimeList);

            if (type == typeof(Guid))
                return typeof(GuidList);

            if (type == typeof(bool))
                return typeof(BoolList);

            return typeof(StringList);
        }

        /// <summary>
        /// The bindings of the parameters of a subreport: a parameter takes a field of the row of the main
        /// report, or a parameter of the main report. Returns the references to these values.
        /// </summary>
        private Dictionary<string, string> GetParameterBindings(XmlNode subreportNode)
        {
            var bindings = new Dictionary<string, string>();

            foreach (XmlNode node in subreportNode.ChildNodes)
            {
                if (node.Name != "ParameterBindings")
                    continue;

                foreach (XmlNode bindingNode in node.ChildNodes)
                {
                    var name = bindingNode.Attributes?["ParameterName"]?.Value;
                    var member = bindingNode.Attributes?["DataMember"]?.Value;
                    string reference = null;

                    if (string.IsNullOrEmpty(name))
                        continue;

                    if (!string.IsNullOrEmpty(member))
                    {
                        reference = ResolveField(member);
                    }
                    else
                    {
                        var parameterNode = FindStorageItem(bindingNode, bindingNode.Attributes["Parameter"]?.Value);
                        var parameterName = parameterNode?.Attributes["Name"]?.Value;

                        if (!string.IsNullOrEmpty(parameterName))
                            reference = ResolveField("Parameters." + parameterName);
                    }

                    if (reference != null)
                        bindings[name] = reference;

                    else
                        errorList.Add($"The binding of the parameter '{name}' of a subreport is not imported.");
                }
            }

            return bindings;
        }

        private static XmlNode FindStorageItem(XmlNode node, string reference)
        {
            if (string.IsNullOrEmpty(reference))
                return null;

            var number = reference.Replace("#Ref-", string.Empty);
            return node.OwnerDocument.SelectSingleNode($"//*[@Ref='{number}']");
        }

        /// <summary>
        /// The values which a user chooses a parameter from: a fixed list, the rows of a data source, or
        /// the two dates of a range.
        /// </summary>
        private void ProcessParameterLookups(XmlNode baseNode)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var variable = report.Dictionary.Variables[node.Attributes?["Name"]?.Value ?? string.Empty];
                var reference = node.Attributes?["ValueSourceSettings"]?.Value ??
                    node.Attributes?["LookUpSettings"]?.Value;
                var settings = FindStorageItem(node, reference);

                if (variable == null || settings == null)
                    continue;

                var settingsType = settings.Attributes["ObjectType"]?.Value ?? string.Empty;

                if (settingsType.Contains("StaticListLookUpSettings"))
                    SetStaticLookup(variable, settings);

                else if (settingsType.Contains("DynamicListLookUpSettings"))
                    SetDynamicLookup(variable, settings);

                else if (settingsType.Contains("RangeParametersSettings"))
                    SetRangeParameters(variable, settings);

                SetListDefaults(variable, node.Attributes["ValueInfo"]?.Value);
            }
        }

        /// <summary>
        /// The values of a parameter with many values which are chosen at the start. A fixed list keeps them
        /// as the checked items. The rows of a data source have no such setting: all of them are chosen.
        /// </summary>
        private void SetListDefaults(StiVariable variable, string value)
        {
            if (!listParameters.Contains(variable.Name) || string.IsNullOrEmpty(value))
                return;

            var keys = variable.DialogInfo.Keys;
            if (variable.DialogInfo.ItemsInitializationType != StiItemsInitializationType.Items || keys.Length == 0)
            {
                errorList.Add($"The default values of the parameter '{variable.Name}' are not imported: {value}");
                return;
            }

            var defaults = new HashSet<string>(value.Split('|'));
            var checkedStates = new bool[keys.Length];

            for (var index = 0; index < keys.Length; index++)
            {
                checkedStates[index] = defaults.Contains(keys[index]);
            }

            variable.DialogInfo.CheckedStates = checkedStates;
        }

        private static void SetStaticLookup(StiVariable variable, XmlNode settings)
        {
            var keys = new List<string>();
            var values = new List<string>();

            foreach (XmlNode valuesNode in settings.ChildNodes)
            {
                if (valuesNode.Name != "LookUpValues")
                    continue;

                foreach (XmlNode node in valuesNode.ChildNodes)
                {
                    var value = node.Attributes?["Value"]?.Value;
                    if (value == null)
                        continue;

                    // the value can be stored among the objects of the report
                    if (value.StartsWith("#Ref-", StringComparison.Ordinal))
                    {
                        var item = FindStorageItem(node, value);
                        value = item?.Attributes["Content"]?.Value ?? item?.Attributes["Name"]?.Value;
                    }

                    if (value == null)
                        continue;

                    keys.Add(value);
                    values.Add(node.Attributes["Description"]?.Value ?? value);
                }
            }

            if (keys.Count == 0)
                return;

            variable.DialogInfo.ItemsInitializationType = StiItemsInitializationType.Items;
            variable.DialogInfo.Keys = keys.ToArray();
            variable.DialogInfo.Values = values.ToArray();
        }

        private void SetDynamicLookup(StiVariable variable, XmlNode settings)
        {
            var reference = settings.Attributes["DataSource"]?.Value.Replace("#Ref-", string.Empty);
            var sourceName = GetDataSourceName(reference, settings.Attributes["DataMember"]?.Value ?? string.Empty);
            var source = report.Dictionary.DataSources[sourceName];
            var valueMember = settings.Attributes["ValueMember"]?.Value;
            var displayMember = settings.Attributes["DisplayMember"]?.Value;

            if (source == null || string.IsNullOrEmpty(valueMember))
                return;

            var keysColumn = ResolveColumn(source, valueMember);
            if (keysColumn == null)
                return;

            var valuesColumn = string.IsNullOrEmpty(displayMember) ? null : ResolveColumn(source, displayMember);

            variable.DialogInfo.ItemsInitializationType = StiItemsInitializationType.Columns;
            variable.DialogInfo.KeysColumn = keysColumn;
            variable.DialogInfo.ValuesColumn = valuesColumn ?? keysColumn;
        }

        // The start and the end of a range are two parameters of their own for the expressions of the report.
        private void SetRangeParameters(StiVariable variable, XmlNode settings)
        {
            foreach (var attributeName in new[] { "StartParameter", "EndParameter" })
            {
                var node = FindStorageItem(settings, settings.Attributes[attributeName]?.Value);
                var name = node?.Attributes["Name"]?.Value;

                if (string.IsNullOrEmpty(name) || CorrectName(name) != name || report.Dictionary.Variables[name] != null)
                    continue;

                var rangeVariable = new StiVariable(string.Empty, name, variable.Type);
                rangeVariable.RequestFromUser = variable.RequestFromUser;
                SetParameterValue(rangeVariable, node.Attributes["ValueInfo"]?.Value);
                report.Dictionary.Variables.Add(rangeVariable);
            }
        }

        private static void SetParameterValue(StiVariable variable, string value)
        {
            if (string.IsNullOrEmpty(value))
                return;

            if (variable.Type == typeof(string))
            {
                variable.Value = value;
                return;
            }

            try
            {
                variable.ValueObject = variable.Type == typeof(Guid)
                    ? (object)new Guid(value)
                    : Convert.ChangeType(value, variable.Type, CultureInfo.InvariantCulture);
            }
            catch (Exception)
            {
                // the default value which is not of the type of the parameter is left out
            }
        }
        #endregion

        #region Methods.Relations
        /// <summary>
        /// A master-detail relation of a SQL data source. A detail report names its data as the path of
        /// the relations: "Orders.OrdersOrderDetails".
        /// </summary>
        private void ProcessSqlRelation(XmlNode baseNode, string dataBaseName)
        {
            var master = baseNode.Attributes["Master"]?.Value;
            var detail = baseNode.Attributes["Detail"]?.Value;
            if (string.IsNullOrEmpty(master) || string.IsNullOrEmpty(detail))
                return;

            var masterName = dataSourceNameCollection[$"{dataBaseName}.{master}"] as string;
            var detailName = dataSourceNameCollection[$"{dataBaseName}.{detail}"] as string;
            var masterSource = masterName != null ? report.Dictionary.DataSources[masterName] : null;
            var detailSource = detailName != null ? report.Dictionary.DataSources[detailName] : null;
            if (masterSource == null || detailSource == null)
                return;

            var relationName = baseNode.Attributes["Name"]?.Value;
            if (string.IsNullOrEmpty(relationName))
                relationName = master + detail;

            var key = $"{masterSource.Name}.{relationName}";
            if (relationDetails.ContainsKey(key))
                return;

            var masterColumns = new List<string>();
            var detailColumns = new List<string>();

            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var masterColumn = node.Attributes?["Master"]?.Value;
                var detailColumn = node.Attributes?["Detail"]?.Value;
                if (node.Name != "KeyColumn" || string.IsNullOrEmpty(masterColumn) || string.IsNullOrEmpty(detailColumn))
                    continue;

                masterColumns.Add(AddColumn(masterSource, masterColumn, typeof(object)).Name);
                detailColumns.Add(AddColumn(detailSource, detailColumn, typeof(object)).Name);
            }

            if (masterColumns.Count == 0)
                return;

            var name = GetFreeRelationName(relationName);
            report.Dictionary.Relations.Add(new StiDataRelation(relationName, name, relationName, masterSource,
                detailSource, masterColumns.ToArray(), detailColumns.ToArray()));

            relationDetails[key] = detailSource.Name;

            if (!arrayRelations.ContainsKey($"{masterSource.Name}>{detailSource.Name}"))
                arrayRelations[$"{masterSource.Name}>{detailSource.Name}"] = name;

            if (!sourceParents.ContainsKey(detailSource.Name))
                sourceParents[detailSource.Name] = masterSource.Name;
        }
        #endregion

        #region Methods.CalculatedFields
        private static Type GetFieldType(string fieldType)
        {
            switch (fieldType)
            {
                case "String":
                    return typeof(string);

                case "Float":
                    return typeof(float);

                case "Byte":
                case "Int16":
                case "Int32":
                case "Int64":
                case "Double":
                case "Decimal":
                case "DateTime":
                case "Boolean":
                case "Guid":
                case "TimeSpan":
                    return Type.GetType("System." + fieldType);

                default:
                    return typeof(object);
            }
        }

        private void ProcessCalculatedFields(XmlNode baseNode)
        {
            var columns = new List<StiCalcDataColumn>();
            var sources = new List<StiDataSource>();
            var expressions = new List<string>();

            // a calculated field can use another one, so all of them come to the sources first
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var name = node.Attributes?["Name"]?.Value;
                if (string.IsNullOrEmpty(name))
                    continue;

                var reference = node.Attributes["DataSource"]?.Value.Replace("#Ref-", "") ?? dataSourceReference;
                var member = node.Attributes["DataMember"]?.Value ?? string.Empty;
                var sourceName = GetDataSourceName(reference, member);
                var source = report.Dictionary.DataSources[sourceName];

                // The data which the file does not describe get their source when a band asks for it, and
                // the fields are read before the bands: the source of the field is made here the same way.
                if (source == null)
                {
                    sourceName = string.IsNullOrEmpty(reference) && member.Length == 0
                        ? mainDataSourceName
                        : GetOpenDataSourceName(reference, member);
                    source = report.Dictionary.DataSources[sourceName];
                }

                if (source == null)
                {
                    ThrowError(baseNode.Name, name, $"The data source of the calculated field '{name}' is not found.");
                    continue;
                }

                if (FindColumn(source, name) != null)
                    continue;

                var type = GetFieldType(node.Attributes["FieldType"]?.Value);
                var column = new StiCalcDataColumn(GetFreeColumnName(source, name), name, type, string.Empty);
                source.Columns.Add(column);

                columns.Add(column);
                sources.Add(source);
                expressions.Add(node.Attributes["Expression"]?.Value ?? string.Empty);
            }

            var storedSourceName = mainDataSourceName;

            for (var index = 0; index < columns.Count; index++)
            {
                if (expressions[index].Trim().Length == 0)
                    continue;

                mainDataSourceName = sources[index].Name;
                var value = TranslateExpression(expressions[index], $"{sources[index].Name}.{columns[index].Name}");
                if (value != null)
                    columns[index].Value = value;
            }

            mainDataSourceName = storedSourceName;
        }
        #endregion

        #region Methods.Expressions
        private string ResolveField(string path)
        {
            // "[?Name]" is written sometimes instead of "?Name"
            if (path.StartsWith("?", StringComparison.Ordinal))
                path = "Parameters." + path.Substring(1);

            if (path.StartsWith("Parameters.", StringComparison.OrdinalIgnoreCase))
            {
                var parameterName = path.Substring(11);
                if (parameterName.Length == 0 || CorrectName(parameterName) != parameterName)
                    return null;

                string alias;
                if (parameterAliases != null && parameterAliases.TryGetValue(parameterName, out alias))
                    return alias;

                // a parameter which the report does not declare gets its value from the application
                if (report.Dictionary.Variables[parameterName] == null)
                    report.Dictionary.Variables.Add(new StiVariable(string.Empty, parameterName, typeof(string)));

                return parameterName;
            }

            if (path.StartsWith(MasterFieldPrefix, StringComparison.Ordinal))
                return path.Substring(MasterFieldPrefix.Length);

            if (path == "DataSource.CurrentRowIndex")
                return "(Line - 1)";

            // the arguments of the event of printing on a page
            if (path == "Arguments.PageIndex")
                return "(PageNumber - 1)";

            if (path == "Arguments.PageCount")
                return "TotalPageCount";

            var source = report.Dictionary.DataSources[mainDataSourceName];
            if (source == null)
                return null;

            if (path == "DataSource.RowCount")
                return $"{source.Name}.Count";

            return ResolveColumn(source, path);
        }

        private string ResolveColumn(StiDataSource source, string path)
        {
            // "^.Field" is a field of the master row
            if (path.StartsWith("^.", StringComparison.Ordinal))
            {
                string parentName;
                if (!sourceParents.TryGetValue(source.Name, out parentName))
                    return null;

                var parentSource = report.Dictionary.DataSources[parentName];
                return parentSource != null ? ResolveColumn(parentSource, path.Substring(2)) : null;
            }

            var column = FindColumn(source, path);
            if (column != null)
                return $"{source.Name}.{column.Name}";

            var dot = path.IndexOf('.');
            if (dot > 0)
            {
                var first = path.Substring(0, dot);
                var rest = path.Substring(dot + 1);
                var key = $"{source.Name}.{first}";

                string relationName;
                if (objectRelations.TryGetValue(key, out relationName))
                {
                    var objectSource = report.Dictionary.DataSources[objectSources[key]];
                    var inner = objectSource != null ? ResolveColumn(objectSource, rest) : null;

                    if (inner == null)
                        return null;

                    return $"{source.Name}.{relationName}{inner.Substring(objectSource.Name.Length)}";
                }

                // An old binding writes the member of the source before the field, "Products.ProductName", and
                // an expression can write the whole path from the root of the data: "data.items.rate".
                for (var index = path.LastIndexOf('.'); index > 0; index = path.LastIndexOf('.', index - 1))
                {
                    var memberSource = FindMemberSource(source, path.Substring(0, index));
                    var reference = memberSource != null ? ResolveColumn(memberSource, path.Substring(index + 1)) : null;

                    if (reference != null)
                        return reference;
                }
            }

            if (source.Columns.Count == 0)
                openSources.Add(source.Name);

            // The schema of a source in the file can be older than its data, and the schema of a JSON source
            // can miss a part of the properties: a field which an expression names is still a column.
            var isQueryColumn = path.IndexOf('.') < 0;

            if (!allowNewColumns || (!openSources.Contains(source.Name) && !isQueryColumn))
                return null;

            // a property of a nested object of such a source, "Customer.Name", is a column with this path
            return $"{source.Name}.{AddColumn(source, path, typeof(object)).Name}";
        }

        /// <summary>
        /// The name of the data source of a report or of a detail report. The data which the file does not
        /// describe come from the application: a table of a DataSet, a list of objects. Such a source gets
        /// the name of its member, and its columns are the fields which the report uses.
        /// </summary>
        private string GetOpenDataSourceName(string reference, string dataMember)
        {
            var name = GetDataSourceName(reference, dataMember);
            if (report.Dictionary.DataSources[name] != null)
                return name;

            var nameInSource = string.IsNullOrEmpty(name) ? "Data" : name;
            var sourceName = GetFreeDataSourceName(nameInSource);
            report.Dictionary.DataSources.Add(new StiDataTableSource(nameInSource, sourceName, nameInSource));
            openSources.Add(sourceName);

            var dataBaseName = dataSourceReferenceCollection[reference ?? string.Empty] as string ?? string.Empty;
            dataSourceNameCollection[$"{dataBaseName}.{dataMember}"] = sourceName;

            return sourceName;
        }

        // The rows of an aggregate: "[]" is the data source of the band itself.
        private string ResolveCollection(string path)
        {
            if (path.Length > 0)
                return null;

            return report.Dictionary.DataSources[mainDataSourceName]?.Name;
        }

        private StiDataSource FindMemberSource(StiDataSource source, string member)
        {
            if (string.Equals(source.Name, member, StringComparison.OrdinalIgnoreCase))
                return source;

            foreach (string key in dataSourceNameCollection.Keys)
            {
                if (key.EndsWith("." + member, StringComparison.OrdinalIgnoreCase))
                    return report.Dictionary.DataSources[(string)dataSourceNameCollection[key]];
            }
            return null;
        }

        /// <summary>
        /// Returns the expression of Stimulsoft, or null when the expression of DevExpress can't be translated.
        /// </summary>
        // The rows of a detail source with the key of the current row are the rows of the current master row.
        // The outer row can't be read inside of an aggregate, but the row of the master source can: the key
        // is compared with the column of the master which the relation names.
        private string ReplaceOuterKeyFilter(Match match)
        {
            var key = match.Groups["key"].Value;

            foreach (StiDataRelation relation in report.Dictionary.Relations)
            {
                if (relation.ChildSource == null || relation.ChildSource.Name != mainDataSourceName ||
                    relation.ParentSource == null || relation.ChildColumns == null || relation.ParentColumns == null)
                    continue;

                var count = Math.Min(relation.ChildColumns.Length, relation.ParentColumns.Length);

                for (var index = 0; index < count; index++)
                {
                    if (!string.Equals(relation.ChildColumns[index], key, StringComparison.OrdinalIgnoreCase))
                        continue;

                    var parentColumn = FindColumn(relation.ParentSource, relation.ParentColumns[index]);
                    if (parentColumn == null)
                        continue;

                    return $"[][[{key}] == [{MasterFieldPrefix}{relation.ParentSource.Name}.{parentColumn.Name}]]";
                }
            }

            return match.Value;
        }

        /// <summary>
        /// An expression which has nothing but comments: it is turned off in the report.
        /// </summary>
        private static bool IsBlankExpression(string expression)
        {
            if (string.IsNullOrWhiteSpace(expression))
                return true;

            return commentRegex.Replace(expression, string.Empty).Trim().Length == 0;
        }

        private string TranslateExpression(string expression, string owner)
        {
            expression = outerKeyFilterRegex.Replace(expression, ReplaceOuterKeyFilter);
            expression = lastCharactersRegex.Replace(expression,
                "Substring(${text}, Len(${text}) - ${count}, ${count})");

            string error;
            var result = StiDevExpressExpressionTranslator.Translate(expression, ResolveField, ResolveCollection,
                listParameters, out error);

            if (result == null)
                errorList.Add($"The expression of '{owner}' is not translated ({error}): {expression.Trim()}");

            return result;
        }

        // The text of a component which shows the value of an expression, "{0:C2}" is the format of DevExpress.
        private static string GetExpressionText(string expression, string format)
        {
            if (string.IsNullOrEmpty(format) || format == "{0}")
                return $"{{{expression}}}";

            return $"{{Format(\"{format.Replace("\\", "\\\\").Replace("\"", "\\\"")}\", {expression})}}";
        }

        private void SetExpressionText(StiText component, string expression, string format)
        {
            var translated = TranslateExpression(expression, component.Name);

            // the expression which is not translated stays as it is written: it is seen and can be fixed by hand
            component.Text = translated != null ? GetExpressionText(translated, format) : expression;
            component.OnlyText = translated == null;
            translatedTexts.Add(component);
        }

        /// <summary>
        /// A binding of the old format: the member of the data source instead of an expression.
        /// Returns the reference to the column, or null when the column is not found.
        /// </summary>
        private string ProcessDataBindings(XmlNode baseNode, StiText component)
        {
            foreach (XmlNode node in baseNode.ChildNodes)
            {
                var dataMember = node.Attributes?["DataMember"]?.Value;
                if (node.Attributes?["PropertyName"]?.Value != "Text" || string.IsNullOrEmpty(dataMember))
                    continue;

                var reference = ResolveField(dataMember);
                if (reference == null)
                {
                    errorList.Add($"The binding of '{component.Name}' is not translated: {dataMember}");
                    return null;
                }

                component.Text = GetExpressionText(reference, node.Attributes["FormatString"]?.Value);
                translatedTexts.Add(component);
                return reference;
            }
            return null;
        }

        // A summary of the old format: the function is a property of the label, the value is its binding.
        private void ProcessSummary(XmlNode baseNode, StiText component, string reference)
        {
            var running = baseNode.Attributes["Running"]?.Value;
            if (reference == null || string.IsNullOrEmpty(running) || running == "None")
                return;

            string function;

            switch (baseNode.Attributes["Func"]?.Value ?? "Sum")
            {
                case "Sum":
                    function = $"Sum({reference})";
                    break;

                case "Avg":
                    function = $"Avg({reference})";
                    break;

                case "Min":
                    function = $"Min({reference})";
                    break;

                case "Max":
                    function = $"Max({reference})";
                    break;

                case "Count":
                    function = "Count()";
                    break;

                case "DCount":
                    function = $"CountDistinct({reference})";
                    break;

                case "RunningSum":
                    function = $"SumRunning({reference})";
                    break;

                case "RecordNumber":
                    function = "Line";
                    break;

                default:
                    errorList.Add($"The summary function '{baseNode.Attributes["Func"].Value}' of '{component.Name}' " +
                        "is not supported.");
                    return;
            }

            component.Text = GetExpressionText(function, baseNode.Attributes["FormatString"]?.Value);
        }

        // A field in the text of a label, "Total: [Total]" or "[Date!MM/dd/yyyy]".
        private string ReplaceEmbeddedField(Match match)
        {
            var name = match.Groups[1].Value;
            string format = null;
            var formatIndex = name.IndexOf('!');

            if (formatIndex > 0)
            {
                format = $"{{0:{name.Substring(formatIndex + 1)}}}";
                name = name.Substring(0, formatIndex);
            }

            var reference = ResolveField(name.Trim());
            return reference != null ? GetExpressionText(reference, format) : match.Value;
        }

        private void CheckExpression(StiText label)
        {
            var text = label.Text?.Value;
            if (translatedTexts.Contains(label) || string.IsNullOrEmpty(text) || text.IndexOf('[') < 0)
                return;

            // a word in brackets is a field only when the data source has such a column
            allowNewColumns = false;
            label.Text = embeddedFieldRegex.Replace(text, ReplaceEmbeddedField);
            allowNewColumns = true;
        }
        #endregion
    }
}
