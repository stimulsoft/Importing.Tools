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
using System.Runtime.InteropServices;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.ReportAppServer.ClientDoc;
using Ras = CrystalDecisions.ReportAppServer.ReportDefModel;
using RasData = CrystalDecisions.ReportAppServer.DataDefModel;

namespace Import.CrystalReports
{
    public sealed partial class StiCrystalReportsHelper
    {
        #region Fields.Ras
        private ISCDReportClientDocument rasClient;
        private Ras.ISCRReportDefinition rasReportDefinition;
        private RasData.ISCRDataDefinition rasDataDefinition;
        private ReportObject lastObject;
        private Ras.ISCRReportObject lastRasObject;
        #endregion

        #region Methods.Ras
        /// <summary>
        /// Ask for embedded bitmaps at open time. Older reports can still be opened by the Engine loader
        /// when the local RAS server rejects the request for images.
        /// </summary>
        internal static ReportDocument OpenReport(string path)
        {
            var report = new ReportDocument();
            try
            {
                // XI R2 needs a loaded document before it can expose ReportClientDocument.
                if (StiCrystalVersion.Loaded.Major == StiCrystalVersion.XiR2)
                {
                    report.Load(path);
                    return report;
                }

                object file = Path.GetFullPath(path);
                try
                {
                    var options = CdReportClientDocumentOpenOptionsEnum.cdReportClientDocumentRetrievePictureImage |
                        CdReportClientDocumentOpenOptionsEnum.cdReportClientDocumentRetrieveTableJoins;
                    report.ReportClientDocument.Open(ref file, (int)options);
                }
                catch (Exception ex) when (ex is COMException || ex is EngineException)
                {
                    report.Dispose();
                    report = new ReportDocument();
                    report.Load(path);
                }

                return report;
            }
            catch
            {
                report.Dispose();
                throw;
            }
        }

        private void InitRasClient(ReportDocument report)
        {
            try
            {
                // Reading this property clears the Engine object cache on an open document.
                rasClient = report.ReportClientDocument;
            }
            catch (Exception ex) when (ex is COMException || ex is EngineException)
            {
                RecordFailure("ReportClientDocument", ex);
            }
        }

        private void ReleaseRasPage()
        {
            lastObject = null;
            lastRasObject = null;
            rasReportDefinition = null;
            rasDataDefinition = null;
        }

        private void InitRasPage()
        {
            ReleaseRasPage();

            if (rasClient == null)
                return;

            try
            {
                if (pictureSubreport == null)
                {
                    rasReportDefinition = rasClient.ReportDefinition;
                    rasDataDefinition = rasClient.DataDefinition;
                }
                else
                {
                    var subreport = rasClient.SubreportController.GetSubreport(pictureSubreport);
                    rasReportDefinition = subreport.ReportDefController.ReportDefinition;
                    rasDataDefinition = subreport.DataDefController.DataDefinition;
                }
            }
            catch (Exception ex) when (ex is COMException || ex is EngineException)
            {
                RecordFailure(pictureSubreport ?? "Report definition", ex);
            }
        }

        private Ras.ISCRSection GetRasSection(Section section)
        {
            try
            {
                return rasReportDefinition?.FindSectionByName(section.Name);
            }
            catch (COMException ex)
            {
                RecordFailure(section.Name, ex);
                return null;
            }
        }

        private Ras.ISCRReportObject GetRasReportObject(ReportObject obj)
        {
            if (ReferenceEquals(lastObject, obj))
                return lastRasObject;

            lastObject = obj;
            lastRasObject = null;
            try
            {
                if (!string.IsNullOrEmpty(obj.Name))
                    lastRasObject = rasReportDefinition?.FindObjectByName(obj.Name);
            }
            catch (COMException ex)
            {
                RecordFailure(obj.Name, ex);
            }

            return lastRasObject;
        }
        #endregion
    }
}
