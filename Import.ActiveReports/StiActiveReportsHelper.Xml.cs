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
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Report;
using Stimulsoft.Report.Dictionary;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region XmlDataSource
        /// <summary>
        /// The path of the elements of the rows from the root of the file. A pattern that starts anywhere
        /// (//ITEM) is looked up in the file; without the file its steps are taken as the path from the root.
        /// </summary>
        private List<string> GetXmlTablePath(string path, string pattern)
        {
            var steps = ParseXmlPattern(pattern);
            if (steps.Count == 0)
            {
                ThrowError(null, null, $"The XPath '{pattern}' of the XML data source is not supported.");
                return steps;
            }

            var isAnywhere = pattern.TrimStart('(').StartsWith("//");
            var file = FindDataFile(path);

            if (file != null)
            {
                var found = FindXmlElementPath(file, steps, isAnywhere);
                if (found != null)
                    return found;

                ThrowError(null, null, $"No element of the XPath '{pattern}' is found in the file '{path}'.");
            }
            else if (isAnywhere)
            {
                ThrowError(null, null, $"The XML file '{path}' is not found: the table of the XPath '{pattern}' " +
                    $"is taken as '{GetXmlTableName(steps)}', check it in the data source.");
            }

            return steps;
        }

        /// <summary>
        /// The names of the elements of an XPath without the predicates: (//A/B)[1]/C gives A, B, C.
        /// </summary>
        private static List<string> ParseXmlPattern(string pattern)
        {
            var text = Regex.Replace(pattern ?? string.Empty, @"\[[^\]]*\]", string.Empty)
                .Replace("(", string.Empty)
                .Replace(")", string.Empty);

            var steps = text.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(step => step.Trim())
                .ToList();

            var isSupported = steps.All(step =>
                step != "*" && step != "." && step != ".." && !step.Contains(":") && !step.StartsWith("@"));

            if (!isSupported)
                return new List<string>();

            return steps;
        }

        /// <summary>
        /// Reads the structure of the file to the first element that matches the steps of the pattern.
        /// </summary>
        private static List<string> FindXmlElementPath(string file, List<string> steps, bool isAnywhere)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                IgnoreComments = true
            };

            var stack = new List<string>();

            try
            {
                using (var reader = XmlReader.Create(file, settings))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType == XmlNodeType.EndElement)
                        {
                            stack.RemoveAt(stack.Count - 1);
                            continue;
                        }

                        if (reader.NodeType != XmlNodeType.Element)
                            continue;

                        stack.Add(reader.LocalName);

                        if (IsXmlPathMatch(stack, steps, isAnywhere))
                            return stack.ToList();

                        if (reader.IsEmptyElement)
                            stack.RemoveAt(stack.Count - 1);
                    }
                }
            }
            catch (XmlException)
            {
            }
            catch (IOException)
            {
            }

            return null;
        }

        private static bool IsXmlPathMatch(List<string> stack, List<string> steps, bool isAnywhere)
        {
            if (stack.Count < steps.Count || !isAnywhere && stack.Count != steps.Count)
                return false;

            var offset = stack.Count - steps.Count;
            for (var index = 0; index < steps.Count; index++)
            {
                if (stack[offset + index] != steps[index])
                    return false;
            }

            return true;
        }

        private static string GetXmlTableName(List<string> path)
        {
            return string.Join("_", path);
        }

        /// <summary>
        /// Looks up a data file: the path itself, the path from the folder of the report, the name of the file
        /// in the folder of the report. An address of the web is not read.
        /// </summary>
        private string FindDataFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || path.Contains("://"))
                return null;

            var candidates = new List<string>();

            try
            {
                if (Path.IsPathRooted(path))
                    candidates.Add(path);

                if (dataFolder != null)
                {
                    candidates.Add(Path.Combine(dataFolder, path));
                    candidates.Add(Path.Combine(dataFolder, Path.GetFileName(path.Replace('\\', '/'))));
                }
            }
            catch (ArgumentException)
            {
            }

            return candidates.FirstOrDefault(File.Exists);
        }

        /// <summary>
        /// A field of XML that is an XPath from the row: ../NUMBER reads the parent element, TOOL/NAME reads
        /// a child element. The field becomes a calculated column that reads the related table.
        /// </summary>
        private StiCalcDataColumn CreateXmlPathColumn(string field, StiReport report)
        {
            var steps = field.Split('/');
            var current = xmlTablePath.ToList();
            var source = xmlSources[GetXmlTableName(current)];
            var relations = new List<string>();

            for (var index = 0; index < steps.Length - 1; index++)
            {
                var step = steps[index].Trim();

                if (step == "." || step.Length == 0)
                    continue;

                if (step == "..")
                {
                    if (current.Count < 2)
                        return null;

                    var child = source;
                    var childElement = current[current.Count - 1];
                    current.RemoveAt(current.Count - 1);
                    source = GetXmlSource(current, report);

                    relations.Add(GetXmlRelation(report, source, child, GetXmlColumn(source, childElement),
                        GetXmlColumn(child, "relationId")));
                }
                else
                {
                    if (step.StartsWith("@") || step.Contains(":") || step.Contains("["))
                        return null;

                    var parent = source;
                    current.Add(step);
                    source = GetXmlSource(current, report);

                    // The child element is one for the row: its table is the parent of the row in the relation.
                    relations.Add(GetXmlRelation(report, source, parent, GetXmlColumn(source, "relationId"),
                        GetXmlColumn(parent, step)));
                }
            }

            var column = GetXmlColumn(source, steps[steps.Length - 1].Trim());
            relations.Insert(0, DataSourceName);
            relations.Add(column);
            var value = string.Join(".", relations);

            return new StiCalcDataColumn(fieldNames[field], field, typeof(object), value);
        }

        private StiDataSource GetXmlSource(List<string> path, StiReport report)
        {
            var tableName = GetXmlTableName(path);

            StiDataSource source;
            if (xmlSources.TryGetValue(tableName, out source))
                return source;

            var name = CreateDataSourceName(path[path.Count - 1], report);
            source = new StiDataTableSource(XmlDatabaseName + "." + tableName, name, name);

            report.Dictionary.DataSources.Add(source);
            xmlSources[tableName] = source;

            return source;
        }

        /// <summary>
        /// Returns the name of the column of the source that reads the column of the table, adds the column.
        /// </summary>
        private static string GetXmlColumn(StiDataSource source, string nameInSource)
        {
            foreach (StiDataColumn column in source.Columns)
            {
                if (column.NameInSource == nameInSource)
                    return column.Name;
            }

            var baseName = StiNameValidator.CorrectName(nameInSource);
            var name = baseName;
            var index = 1;

            while (source.Columns.Contains(name))
            {
                name = baseName + index++;
            }

            source.Columns.Add(new StiDataColumn(nameInSource, name, nameInSource, typeof(object)));
            return name;
        }

        private static string GetXmlRelation(StiReport report, StiDataSource parent, StiDataSource child,
            string parentColumn, string childColumn)
        {
            foreach (StiDataRelation relation in report.Dictionary.Relations)
            {
                if (relation.ParentSource == parent && relation.ChildSource == child)
                    return relation.Name;
            }

            // The name differs from the names of the columns: a column of the row has the name of the element.
            var baseName = StiNameValidator.CorrectName(parent.Name) + "Relation";
            var name = baseName;
            var index = 1;

            while (report.Dictionary.Relations.Contains(name))
            {
                name = baseName + index++;
            }

            report.Dictionary.Relations.Add(new StiDataRelation(name, name, name, parent, child,
                new[] { parentColumn }, new[] { childColumn }));

            return name;
        }

        private static string CreateDataSourceName(string baseName, StiReport report)
        {
            baseName = StiNameValidator.CorrectName(baseName);
            var name = baseName;
            var index = 1;

            while (report.Dictionary.DataSources.Contains(name) || name == DataSourceName)
            {
                name = baseName + index++;
            }

            return name;
        }
        #endregion
    }
}
