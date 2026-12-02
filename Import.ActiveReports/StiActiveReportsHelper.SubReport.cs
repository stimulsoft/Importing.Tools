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
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region Consts
        private const int MaxSubReportDepth = 4;
        #endregion

        #region SubReport
        /// <summary>
        /// The report of a subreport is another RPX file: it is named by ReportName or the script loads it,
        /// subReport1.Report = report; report.LoadLayout("rptSub.rpx"). The layout is imported to a page of
        /// the report, which the engine prints only in the subreport.
        /// </summary>
        private void ProcessSubReports(StiReport report, bool hasData)
        {
            foreach (var subReport in subReports)
            {
                var component = subReport.Item1;
                var file = FindDataFile(GetSubReportFile(subReport.Item2));

                if (file == null)
                {
                    ThrowError(null, null, $"The report of the subreport '{component.Name}' is not found beside " +
                        "the report, the subreport is empty.");
                    continue;
                }

                var fullPath = Path.GetFullPath(file);
                if (subReportDepth >= MaxSubReportDepth || subReportFiles.Contains(fullPath))
                    continue;

                XmlDocument document;
                try
                {
                    document = new XmlDocument { XmlResolver = null };
                    document.Load(file);
                }
                catch (XmlException)
                {
                    ThrowError(null, null, $"The report of the subreport '{component.Name}' cannot be read.");
                    continue;
                }

                if (document.DocumentElement?.Name != "ActiveReportsLayout")
                    continue;

                var page = new StiPage(report);
                page.Name = CreatePageName(report, component.Name + "Page");
                page.Margins = new StiMargins(0, 0, 0, 0);
                report.Pages.Add(page);

                var helper = new StiActiveReportsHelper();
                helper.errorList = errorList;
                helper.dataFolder = dataFolder;
                helper.subReportDepth = subReportDepth + 1;
                helper.subReportFiles = new HashSet<string>(subReportFiles, StringComparer.OrdinalIgnoreCase)
                {
                    fullPath
                };
                helper.layoutName = "the subreport " + component.Name;
                helper.dataSourceName = CreateDataSourceName(component.Name + "Data", report);
                helper.ProcessSubReportLayout(document.DocumentElement, report, page, component.Name);

                component.SubReportPage = page;

                if (hasData)
                {
                    LinkSubReportParameters(helper, report);
                    LinkSubReportXml(helper, subReport.Item2, report);
                }
            }
        }

        /// <summary>
        /// Imports the layout of a subreport to its page: the settings of the report and of the page are
        /// the settings of the main report, the components get new names when the report has them already.
        /// </summary>
        private void ProcessSubReportLayout(XmlNode rootNode, StiReport report, StiPage page, string subReportName)
        {
            existingNames = new HashSet<string>(report.GetComponents().Cast<StiComponent>().Select(item => item.Name),
                StringComparer.OrdinalIgnoreCase);

            namePrefix = subReportName + "_";
            ProcessLayout(rootNode, report, page, isSubReport: true);
        }

        /// <summary>
        /// The file of the report of a subreport: its ReportName or the file the script loads for it.
        /// </summary>
        private string GetSubReportFile(XmlNode baseNode)
        {
            var reportName = baseNode.Attributes["ReportName"]?.Value;
            if (!string.IsNullOrEmpty(reportName))
            {
                return reportName.EndsWith(".rpx", StringComparison.OrdinalIgnoreCase)
                    ? reportName
                    : reportName + ".rpx";
            }

            var name = baseNode.Attributes["Name"]?.Value;
            if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(scriptText))
                return null;

            var isVb = scriptLanguage != null && scriptLanguage.StartsWith("VB", StringComparison.OrdinalIgnoreCase);
            var code = RemoveScriptComments(scriptText, isVb);

            var assign = Regex.Match(code, @"\b" + Regex.Escape(name) + @"\s*\.\s*Report\s*=\s*(?<value>[^;\r\n]+)");
            if (!assign.Success)
                return null;

            var value = assign.Groups["value"].Value.Trim();

            var created = Regex.Match(value, @"^new\s+(?<type>[\w.]+)\s*\(");
            if (created.Success && !created.Groups["type"].Value.EndsWith("SectionReport"))
                return created.Groups["type"].Value.Split('.').Last() + ".rpx";

            var variable = Regex.Replace(value, @"^(this|Me)\.", string.Empty);
            if (!Regex.IsMatch(variable, @"^\w+$"))
                return null;

            var load = Regex.Match(code, @"\b" + Regex.Escape(variable) + @"\s*\.\s*LoadLayout\s*\((?<args>[^;\r\n]*)");
            if (!load.Success)
                return null;

            var file = Regex.Match(load.Groups["args"].Value, @"(?<file>[^""\\/]+\.rpx)""", RegexOptions.IgnoreCase);
            return file.Success ? file.Groups["file"].Value : null;
        }

        /// <summary>
        /// A parameter of the query of a subreport takes the value of the field of the main report with
        /// its name: the query reads the field and the data source is connected again on every row.
        /// </summary>
        private void LinkSubReportParameters(StiActiveReportsHelper helper, StiReport report)
        {
            var sqlSource = helper.layoutDataSource as StiSqlSource;
            if (sqlSource == null || helper.sqlParameters.Count == 0)
                return;

            foreach (var parameter in helper.sqlParameters)
            {
                var column = GetFieldName(parameter.Value);
                sqlSource.SqlCommand = sqlSource.SqlCommand.Replace(
                    "{" + parameter.Key + "}", "{" + dataSourceName + "." + column + "}");

                // The variable the subreport made for the parameter is not needed now.
                var variable = report.Dictionary.Variables[parameter.Key];
                if (variable != null && helper.createdVariables.Contains(parameter.Key))
                    report.Dictionary.Variables.Remove(variable);
            }

            sqlSource.ReconnectOnEachRow = true;
        }

        /// <summary>
        /// A subreport with DataField of an XML report shows the child elements of the current row: its data
        /// source reads the child table of the database of the main report and is joined to its row.
        /// </summary>
        private void LinkSubReportXml(StiActiveReportsHelper helper, XmlNode baseNode, StiReport report)
        {
            var dataField = baseNode.Attributes["DataField"]?.Value;
            if (string.IsNullOrEmpty(dataField) || xmlTablePath == null || xmlTablePath.Count == 0)
                return;

            var childSource = helper.layoutDataSource as StiDataStoreSource;
            if (childSource == null || helper.dataBands.Count == 0 || dataBands.Count == 0)
                return;

            var childPath = xmlTablePath.ToList();
            childPath.Add(dataField);
            var childTable = GetXmlTableName(childPath);

            // The sources of the subreport read its own file, they move to the database of the main report.
            var ownDatabase = helper.xmlTablePath != null ? helper.xmlDatabaseName : null;
            childSource.NameInSource = xmlDatabaseName + "." + childTable;

            if (ownDatabase != null)
            {
                foreach (var source in report.Dictionary.DataSources.OfType<StiDataStoreSource>())
                {
                    if (source.NameInSource != null && source.NameInSource.StartsWith(ownDatabase + "."))
                        source.NameInSource = xmlDatabaseName + source.NameInSource.Substring(ownDatabase.Length);
                }

                var database = report.Dictionary.Databases[ownDatabase];
                if (database != null)
                    report.Dictionary.Databases.Remove(database);
            }

            var parentSource = xmlSources[GetXmlTableName(xmlTablePath)];
            var relation = GetXmlRelation(report, parentSource, childSource, GetXmlColumn(parentSource, dataField),
                GetXmlColumn(childSource, "relationId"));

            foreach (var dataBand in helper.dataBands)
            {
                dataBand.MasterComponent = dataBands[0];
                dataBand.DataRelationName = relation;
            }
        }

        /// <summary>
        /// Gives new names to the components of a subreport that the report has already.
        /// </summary>
        private void RenameSubReportComponents(StiPage page)
        {
            foreach (StiComponent component in page.GetComponents())
            {
                if (string.IsNullOrEmpty(component.Name) || !existingNames.Contains(component.Name))
                {
                    existingNames.Add(component.Name ?? string.Empty);
                    continue;
                }

                var baseName = StiNameValidator.CorrectName(namePrefix + component.Name);
                var name = baseName;
                var index = 1;

                while (existingNames.Contains(name))
                {
                    name = baseName + ++index;
                }

                component.Name = name;
                existingNames.Add(name);
            }
        }

        private static string CreatePageName(StiReport report, string baseName)
        {
            baseName = StiNameValidator.CorrectName(baseName);
            var name = baseName;
            var index = 1;

            while (report.Pages[name] != null || report.GetComponentByName(name) != null)
            {
                name = baseName + ++index;
            }

            return name;
        }
        #endregion
    }
}
