#region Copyright (C) 2003-2025 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2025 Stimulsoft     							}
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
#endregion Copyright (C) 2003-2025 Stimulsoft

using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using Stimulsoft.Report;
using Stimulsoft.Report.Dictionary;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.CrossTab;
using Stimulsoft.Base;
using Stimulsoft.Base.Drawing;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using Import.CrystalReports.Formulas;
using System.Runtime.ExceptionServices;
using Regex = System.Text.RegularExpressions.Regex;
using RegexOptions = System.Text.RegularExpressions.RegexOptions;
using Ras = CrystalDecisions.ReportAppServer.ReportDefModel;

namespace Import.CrystalReports
{
    /// <summary>
    /// Class helps converts Crystal Reports templates to Stimulsoft Reports templates.
    /// </summary>
    [System.Security.SecuritySafeCritical]
    [System.Security.SuppressUnmanagedCodeSecurity]
	public sealed partial class StiCrystalReportsHelper
	{
        #region Enums
        public enum CrTextFormatEnum
        {
            crTextFormatStandardText,
            crTextFormatRTFText,
            crTextFormatHTMLText
        }

        public enum CrTextRotationAngleEnum
        {
            crRotationAngleRotate0,
            crRotationAngleRotate90,
            crRotationAngleRotate270
        }
        #endregion

        #region Options
        //if true - use StiPrimitives, else use Shapes
        private bool usePrimitives = true;
        #endregion

        #region Constants
        //private const float unit = 0.0017761989342806394316163410301954f; //cm
        //private const float unit = 1f / 1440 * 2.54;     //cm
        private const float unit = 1f / 1440 * 100;     //hi
        #endregion

        #region Variables
        private StiDataSource mainDataSource = null;
		private Hashtable htDataBaseNames = null;
		private Hashtable htTableNameToDatabase = null;
		private Hashtable htTableNameToDataSource = null;
		private Hashtable htDataSourceToNameWithRelation = null;
		private Hashtable htDataSourceParent = null;
		private Hashtable htFieldNameConversion = null;
        private Hashtable htVariableConversion = null;
        private Hashtable textConversion = null;
        private ArrayList textConversionSorted = null;
        private bool flagTextConversionSorted = false;
        private Regex textConversionRegex;
        private string[] sortFields = null;
        private ArrayList groupFields = null;
        private int groupFieldsCounter = 0;
        private ArrayList summaryFieldsList = null;
        private ArrayList subreportsList = null;
        private HashSet<StiPage> fittedSubreportPages = new HashSet<StiPage>();
        private HashSet<string> linkedParameters = new HashSet<string>();
        private Dictionary<StiSqlSource, string> sqlSelections = new Dictionary<StiSqlSource, string>();
        private HashSet<StiSqlSource> tableSources = new HashSet<StiSqlSource>();
        private Dictionary<string, string> linkedParameterSources = new Dictionary<string, string>();
        private StiReport stimulReport = null;
        private ArrayList dataSourcesOnThisPage = null;
        #endregion

        public List<StiWarning> warningList = new List<StiWarning>();
        private static string internalVersion = StiReport.GetReportVersion();

        #region Utils
        /// <summary>
        /// The paths of the fields of a source and of its parents through the relations. With keepNamed a source
        /// which already has its path keeps it: a table left out of the query must not give its path to the tables
        /// of the main source.
        /// </summary>
        private void MakeTableNameRecursive(StiDataSource table, string baseName, bool keepNamed = false)
		{
            if (keepNamed && htDataSourceToNameWithRelation.ContainsKey(table))
                return;

			string currentName = baseName + ".";
			htDataSourceToNameWithRelation[table] = currentName;
			StiDataRelationsCollection drc = table.GetParentRelations();
			foreach (StiDataRelation relation in drc)
			{
				MakeTableNameRecursive(relation.ParentSource, currentName + relation.Name, keepNamed);
			}
		}

		private static string FieldNameCorrection(string baseName)
		{
			StringBuilder sb = new StringBuilder(baseName);
			int charIndex = 0;
			for (int pos = 0; pos < baseName.Length; pos++)
			{
				if (baseName[pos] == ' ')
				{
					sb.Remove(charIndex, 1);
					if (charIndex < sb.Length && Char.IsLetter(sb[charIndex]))
					{
						sb[charIndex] = Char.ToUpper(sb[charIndex]);
					}
				}
				else charIndex++;
			}
			for (int pos = 0; pos < sb.Length; pos++)
			{
				if (!(Char.IsLetterOrDigit(sb[pos]) || sb[pos] == '_' || sb[pos] == '.')) sb[pos] = '_';
			}
			baseName = sb.ToString();
			return baseName;
		}

        public class myComparerClass : IComparer    //sort list by strings length in revese order
        {
            int IComparer.Compare(object x, object y)
            {
                return (((DictionaryEntry)y).Key as string).Length.CompareTo((((DictionaryEntry)x).Key as string).Length);
            }
        }

        private string ReplaceFieldsAndVariables(string text)
        {
            if (textConversionSorted == null || textConversionSorted.Count != textConversion.Count || !flagTextConversionSorted)
            {
                textConversionSorted = new ArrayList();
                foreach (DictionaryEntry de in textConversion)
                {
                    textConversionSorted.Add(de);
                }
                IComparer myComparer = new myComparerClass();
                textConversionSorted.Sort(myComparer);
                flagTextConversionSorted = true;
                textConversionRegex = textConversionSorted.Count > 0
                    ? new Regex(string.Join("|", textConversionSorted.Cast<DictionaryEntry>()
                        .Select(de => Regex.Escape((string)de.Key))), RegexOptions.CultureInvariant)
                    : null;
            }

            // One pass over the text: the replacement one by one changed the result of a longer name again,
            // {NNM1.SeriesName} became {OINV.NNM1.SeriesName} and then {OINV.OINV.NNM1.SeriesName} (G1197)
            if (string.IsNullOrEmpty(text) || textConversionRegex == null)
                return text;

            return textConversionRegex.Replace(text, match => (string)textConversion[match.Value]);
        }

        private void AddRangeToHashtable(Hashtable main, Hashtable range)
        {
            foreach (DictionaryEntry de in range)
            {
                main[de.Key] = de.Value;
            }
        }

        private string CheckComponentsNames(string name)
        {
            return CreateMemberName(name);
        }

        public static string ReplaceSymbols(string str)
        {
            StringBuilder sb = new StringBuilder(str);
            for (int pos = 0; pos < sb.Length; pos++)
            {
                //if ((!(Char.IsLetterOrDigit(sb[pos]) || sb[pos] == '_')) & (!(sb[pos] == '.'))) sb[pos] = '_';
                if (!(Char.IsLetterOrDigit(sb[pos]) || sb[pos] == '_')) sb[pos] = '_';
            }
            return sb.ToString();
        }

        private static string NormalizeEndOfLineSymbols(string inputText)
        {
            if (inputText == null || inputText.Length < 2 || (inputText.IndexOf('\r') == -1 && inputText.IndexOf('\n') == -1))
                return inputText;

            var sb = new StringBuilder();
            for (var index = 0; index < inputText.Length; index++)
            {
                var ch = inputText[index];
                if (ch == '\r' || ch == '\n')
                {
                    if (index + 1 < inputText.Length)
                    {
                        var ch2 = inputText[index + 1];
                        if ((ch2 == '\r' || ch2 == '\n') && (ch2 != ch))
                            index++;
                    }
                    sb.Append("\r\n");
                }
                else
                {
                    sb.Append(ch);
                }
            }

            return sb.ToString();
        }

        public static List<string> SplitString(string inputString)
        {
            var stringList = new List<string>();
            if (inputString == null) inputString = string.Empty;

            var st = new StringBuilder();
            foreach (char ch in inputString)
            {
                if (ch == '\n') continue;
                if (ch == '\r')
                {
                    stringList.Add(st.ToString().TrimEnd());
                    st.Length = 0;
                }
                else
                {
                    st.Append(ch);
                }
            }
            if (st.Length > 0) stringList.Add(st.ToString().TrimEnd());
            if (stringList.Count == 0) stringList.Add(string.Empty);

            return stringList;
        }

        private Color GetBackgroundColorFromBorder(Border border)
        {
            Color color = border.BackgroundColor;

            object obj1 = GetPropertyFromHiddenObject(border, "RasBorder.BackgroundColor");
            if (obj1 != null)
            {
                uint backColor = (uint)obj1;
                backColor = backColor ^ 0xFF000000;
                color = Color.FromArgb((int)backColor);
            }
            return color;
        }

        private float GetTextRotationAngle(ReportObject obj, string section)
        {
            CrTextRotationAngleEnum rotationAngle = CrTextRotationAngleEnum.crRotationAngleRotate0;
            object objj = GetPropertyFromHiddenComObject(obj, section + ".Format.TextRotationAngle");
            if (objj != null)
            {
                rotationAngle = (CrTextRotationAngleEnum)objj;
            }

            float angle = 0;
            switch (rotationAngle)
            {
                case CrTextRotationAngleEnum.crRotationAngleRotate90:
                    angle = 90;
                    break;

                case CrTextRotationAngleEnum.crRotationAngleRotate270:
                    angle = 270;
                    break;

                default:
                    angle = 0;
                    break;
            }
            return angle;
        }
        #endregion

        #region Get hidden properties
        private static object GetPropertyFromHiddenObject(object parentObj, string property)
        {
            if (parentObj == null) return null;
            string main = property;
            string subs = null;
            int posDot = property.IndexOf('.');
            if (posDot != -1)
            {
                main = property.Substring(0, posDot);
                subs = property.Substring(posDot + 1);
            }

            object obj = null;
            Type typeFormat1 = parentObj.GetType();
            System.Reflection.PropertyInfo infoFormat1 = typeFormat1.GetProperty(main, BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
            if (infoFormat1 != null)
            {
                obj = infoFormat1.GetValue(parentObj, null);  //get object
            }

            if (subs != null)
            {
                return GetPropertyFromHiddenObject(obj, subs);
            }
            return obj;
        }

        private static object GetPropertyFromHiddenComObject(object parentObj, string property)
        {
            if (parentObj == null) return null;
            string main = property;
            string subs = null;
            int posDot = property.IndexOf('.');
            if (posDot != -1)
            {
                main = property.Substring(0, posDot);
                subs = property.Substring(posDot + 1);
            }

            object obj = null;
            try
            {
                obj = parentObj.GetType().InvokeMember(
                    main,
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance |
                     BindingFlags.IgnoreCase | BindingFlags.GetProperty | BindingFlags.GetField,
                    null,
                    parentObj,
                    null);
            }
            catch
            {
                obj = null;
            }

            if (subs != null)
            {
                return GetPropertyFromHiddenComObject(obj, subs);
            }
            return obj;
        }
        #endregion

        public StiReport Convert(ReportDocument crystalReport)
        {
            return Convert(crystalReport, null, true);
        }
    
		public StiReport Convert(ReportDocument crystalReport, IStiTreeLog log, bool usePrimitives)
		{
            if (log == null)
                log = new StiNullTreeLog();

            IsPartial = false;
            warningList.Clear();
            this.usePrimitives = usePrimitives;
            this.mainDocument = crystalReport;
            log.OpenLog("Report");

			stimulReport = new StiReport();
            stimulReport.MetaTags.Add("InternalVersion", internalVersion);
			try
            {
                InitRasClient(crystalReport);

                #region Report Parameters
                log.OpenNode("Report Parameters");

				stimulReport.ReportUnit = StiReportUnitType.HundredthsOfInch;

				stimulReport.ReportAuthor =	crystalReport.SummaryInfo.ReportAuthor;
                log.WriteNode(" Report Author: ", stimulReport.ReportAuthor);

				stimulReport.ReportDescription = crystalReport.SummaryInfo.ReportComments;
                log.WriteNode(" Report Description: ", stimulReport.ReportDescription);

				stimulReport.ReportAlias = crystalReport.SummaryInfo.ReportTitle;
                log.WriteNode(" Report Alias: ", stimulReport.ReportAlias);

                log.CloseNode();
                #endregion

                stimulReport.Info.ShowHeaders = false;
                InitMemberNames(crystalReport);
                memberNames.Add(stimulReport.Pages[0].Name);

                if ((crystalReport.Subreports != null) && (crystalReport.Subreports.Count > 0))
                {
                    for (int indexPage = 0; indexPage < crystalReport.Subreports.Count; indexPage++)
                    {
                        StiPage page = new StiPage(stimulReport);
                        page.Name = CreateMemberName(crystalReport.Subreports[indexPage].Name);
                        stimulReport.Pages.Add(page);
                    }
                }

                sqlSelections.Clear();
                tableSources.Clear();
                ImportPage(stimulReport.Pages[0], crystalReport, false, log);

                if ((crystalReport.Subreports != null) && (crystalReport.Subreports.Count > 0))
                {
                    for (int indexPage = 0; indexPage < crystalReport.Subreports.Count; indexPage++)
                    {
                        log.OpenNode(string.Format("Subreport: {0}", crystalReport.Subreports[indexPage].Name));
                        ImportPage(stimulReport.Pages[1 + indexPage], crystalReport.Subreports[indexPage], true, log);
                        log.CloseNode();
                    }
                }

                ApplySqlSelections();
            }
            catch (Exception ex) when (CanContinue(ex))
            {
                RecordFailure("Report", ex);
            }
            finally
            {
                ReleaseRasPage();
                rasClient = null;
                mainDocument = null;
            }

            #region Postprocess report
            stimulReport.Info.ShowHeaders = true;
            stimulReport.Info.ForceDesigningMode = true;    //force DockToContainer for components with Enabled=false
            foreach (StiPage page in stimulReport.Pages)
            {
                try
                {
                    page.DockToContainer();
                    page.Correct();
                }
                catch (Exception ex) when (CanContinue(ex))
                {
                    RecordFailure(page.Name, ex);
                }
            }
            stimulReport.Info.ForceDesigningMode = false;

            foreach (StiComponent comp in stimulReport.GetComponents())
            {
                comp.Linked = false;
            }

            foreach (StiDataSource ds in stimulReport.Dictionary.DataSources)
            {
                ds.Columns.Sort(StiSortOrder.Asc);
            }
            #endregion

            log.OpenNode("Warnings");
            foreach (var warning in warningList)
            {
                log.WriteNode(warning.Message);
            }
            log.CloseNode();

            log.CloseLog();

			return stimulReport;
		}

        public bool IsPartial { get; private set; }

        private static bool CanContinue(Exception error)
        {
            return !(error is OutOfMemoryException || error is AccessViolationException ||
                error is StackOverflowException || error is OperationCanceledException);
        }

        private void RecordFailure(string location, Exception error)
        {
            IsPartial = true;
            var message = $"Partial import at {location}: {error.GetBaseException().Message}";
            warningList.Add(new StiWarning(message, error.ToString()));
        }

        private void ImportPage(StiPage page, ReportDocument report, bool subreport, IStiTreeLog log)
        {
            try
            {
                AddPage(page, report, subreport, log);
            }
            catch (Exception ex) when (CanContinue(ex))
            {
                RecordFailure(page.Name, ex);
            }
            finally
            {
                stimulReport.Info.ForceDesigningMode = false;
            }
        }

        #region Adds
        /// <summary>
        /// A report with the default paper size (or with a size which PaperKind doesn't know) has no name of the
        /// paper, and the page kept the size of a new page: Letter instead of A4. Crystal gives the size of the
        /// content of such a page, so the page is this content plus the margins.
        /// </summary>
        private static void SetPageSizeByContent(StiPage page, ReportDocument crystalReport)
        {
            var contentWidth = crystalReport.PrintOptions.PageContentWidth;
            var contentHeight = crystalReport.PrintOptions.PageContentHeight;
            if (contentWidth <= 0 || contentHeight <= 0)
                return;

            page.PageWidth = Math.Round(contentWidth * unit + page.Margins.Left + page.Margins.Right, 2);
            page.PageHeight = Math.Round(contentHeight * unit + page.Margins.Top + page.Margins.Bottom, 2);
        }

        /// <summary>
        /// The page of a subreport had the size of a new page, and the engine renders the bands by the width of
        /// this page: the objects to the right of it were cut off, though the subreport object is wider. The page
        /// takes the width of the widest object which shows it.
        /// </summary>
        private static void SetSubreportPageWidth(StiPage page, double width, HashSet<StiPage> fittedPages)
        {
            if (width <= 0)
                return;

            var pageWidth = Math.Round(width + page.Margins.Left + page.Margins.Right, 2);
            if (fittedPages.Add(page) || pageWidth > page.PageWidth)
                page.PageWidth = pageWidth;
        }

        private void AddPage(StiPage page, ReportDocument crystalReport, bool isSubReport, IStiTreeLog log)
        {
            pictureSubreport = isSubReport ? crystalReport.Name : null;
            InitRasPage();
            InitFormulas(page);
            SetFormulaMetadata(rasDataDefinition);
            AddCustomFunctions();
            InitCharts();

            #region Page Parameters
            page.TitleBeforeHeader = true;
            //page.LargeHeight = true;

            if (!isSubReport)
            {
	            log.OpenNode("Page Parameters");

                page.PaperSize = (System.Drawing.Printing.PaperKind)crystalReport.PrintOptions.PaperSize;
                bool flag = false;
                try
                {
                    string paperKindName = Enum.GetName(typeof (PaperKind), page.PaperSize);
                    if (paperKindName == null) flag = true;
                }
                catch
                {
                    flag = true;
                }
                if (flag)
                {
                    page.PaperSize = PaperKind.Custom;
                }
                log.WriteNode("Paper Size: ", page.PaperSize.ToString());

	            double marginsBottom = Math.Round(crystalReport.PrintOptions.PageMargins.bottomMargin * unit, 2);
	            log.WriteNode("Page Margin Bottom: ", marginsBottom);
	
	            double marginsLeft = Math.Round(crystalReport.PrintOptions.PageMargins.leftMargin * unit, 2);
	            log.WriteNode("Page Margin Left: ", marginsLeft);
	
	            double marginsRight = Math.Round(crystalReport.PrintOptions.PageMargins.rightMargin * unit, 2);
	            log.WriteNode("Page Margin Right: ", marginsRight);
	
	            double marginsTop = Math.Round(crystalReport.PrintOptions.PageMargins.topMargin * unit, 2);
	            log.WriteNode("Page Margin Top: ", marginsTop);

                page.Margins = new StiMargins(marginsLeft, marginsRight, marginsTop, marginsBottom);

                if (crystalReport.PrintOptions.PaperOrientation == PaperOrientation.Landscape)
                {
                    page.Orientation = StiPageOrientation.Landscape;
                }
                else
                {
                    page.Orientation = StiPageOrientation.Portrait;
                }
	            log.WriteNode("Page Orientation: ", page.Orientation);

                if (page.PaperSize == PaperKind.Custom)
                    SetPageSizeByContent(page, crystalReport);

	            log.CloseNode();
            }
            #endregion

            #region DataBases
            log.OpenNode("Databases");

            htDataBaseNames = new Hashtable();
            htTableNameToDatabase = new Hashtable();
            htTableNameToDataSource = new Hashtable();
            dataSourcesOnThisPage = new ArrayList();

            #region for CrystalReport v10 managed 2.5
            //foreach (IConnectionInfo conInfo in crystalReport.DataSourceConnections)
            //{
            //    string DataBaseName = conInfo.DatabaseName;
            //    string DataBaseDll = null;
            //    string QEDataBaseName = null;
            //    string QEDataBaseType = null;
            //    string QELogonDataBaseName = null;
            //    string QELogonDataBaseType = null;
            //    string QEServerDescription = null;
            //    bool QESqlDB = false;
            //    string foundNewNameValue = null;

            //    foreach (NameValuePair2 nameValue in conInfo.Attributes.Collection)
            //    {
            //        #region Get Connection Info Attributes
            //        switch (nameValue.Name as string)
            //        {
            //            case "Database DLL":
            //                DataBaseDll = (string)nameValue.Value;
            //                break;

            //            case "QE_DatabaseName":
            //                QEDataBaseName = (string)nameValue.Value;
            //                break;

            //            case "QE_DatabaseType":
            //                QEDataBaseType = (string)nameValue.Value;
            //                break;

            //            case "QE_LogonProperties":
            //                #region LogonProperties
            //                DbConnectionAttributes logonAttributes = (DbConnectionAttributes)nameValue.Value;
            //                foreach (NameValuePair2 nameValue2 in logonAttributes.Collection)
            //                {
            //                    switch (nameValue2.Name as string)
            //                    {
            //                        case "Database Name":
            //                            QELogonDataBaseName = (string)nameValue2.Value;
            //                            break;

            //                        case "Database Type":
            //                            QELogonDataBaseType = (string)nameValue2.Value;
            //                            break;

            //                        default:
            //                            foundNewNameValue = "Yes";
            //                            break;
            //                    }
            //                }
            //                #endregion
            //                break;

            //            case "QE_ServerDescription":
            //                QEServerDescription = (string)nameValue.Value;
            //                break;

            //            case "QE_SQLDB":
            //                QESqlDB = (bool)nameValue.Value;
            //                break;

            //            default:
            //                foundNewNameValue = "Yes";
            //                break;
            //        }
            //        #endregion
            //    }

            //    htDataBaseNames[DataBaseName] = DataBaseName;
            //    string databaseConnectionString = null;
            //    bool dataBaseIsOleDB = false;
            //    switch (QELogonDataBaseType)
            //    {
            //        case "Access":
            //            databaseConnectionString = string.Format(
            //                "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};User Id=admin;Password=;",
            //                conInfo.ServerName);
            //            dataBaseIsOleDB = true;
            //            break;

            //        case "DBase":
            //            databaseConnectionString = "Provider=VFPOLEDB.1;Data Source=C:\\";
            //            dataBaseIsOleDB = true;
            //            break;
            //    }

            //    if (dataBaseIsOleDB)
            //    {
            //        StiOleDbDatabase database = new StiOleDbDatabase(DataBaseName, databaseConnectionString);
            //        bool founded = false;
            //        foreach (StiDatabase tempDataBase in stimulReport.Dictionary.Databases)
            //        {
            //            if (tempDataBase.Name == database.Name) founded = true;
            //        }
            //        if (!founded)
            //        {
            //            stimulReport.Dictionary.Databases.Add(database);
            //        }
            //    }
            //}
            #endregion

            #region for CrystalReport v9 managed 1.1
            //foreach (Table table in crystalReport.Database.Tables)
            //{
            //    string crDatabaseName = table.LogOnInfo.ConnectionInfo.DatabaseName;
            //    string crServerName = table.LogOnInfo.ConnectionInfo.ServerName;
            //    if (crDatabaseName == string.Empty) crDatabaseName = crServerName;
            //    if (crDatabaseName == string.Empty) crDatabaseName = table.Name;

            //    if (htDataBaseNames[crDatabaseName] == null)
            //    {
            //        #region make new database
            //        string databaseName = string.Empty;
            //        string databaseConnectionString = string.Empty;
            //        StiDatabase database = null;

            //        //database Access/Excell
            //        if (crServerName.ToLower().EndsWith(".mdb") ||
            //            crServerName.ToLower().EndsWith(".xls"))
            //        {
            //            databaseConnectionString = string.Format(
            //                "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};User Id={1};Password={2};",
            //                crServerName,
            //                table.LogOnInfo.ConnectionInfo.UserID,
            //                table.LogOnInfo.ConnectionInfo.Password);
            //            databaseName = crServerName.Replace(':', '*');
            //            int symIndex = databaseName.LastIndexOf('\\');
            //            if ((symIndex != -1) && (symIndex < databaseName.Length - 1))
            //            {
            //                databaseName = databaseName.Substring(symIndex + 1);
            //            }
            //            database = new StiOleDbDatabase(databaseName, databaseConnectionString);
            //        }

            //        //database SQL
            //        if ((crServerName != crDatabaseName) && (table.Location.ToLower().IndexOf(".dbo.") != -1))
            //        {
            //            databaseConnectionString = string.Format(
            //                "Server={0};Database={1};User ID={2};Password={3};Trusted_Connection=True;",
            //                crServerName,
            //                crDatabaseName,
            //                table.LogOnInfo.ConnectionInfo.UserID,
            //                table.LogOnInfo.ConnectionInfo.Password);
            //            databaseName = crDatabaseName;
            //            database = new StiSqlDatabase(databaseName, databaseConnectionString);
            //        }

            //        //another databases
            //        if (database == null)
            //        {
            //            databaseConnectionString = string.Format(
            //                "Provider=  ;Data Source={0};User Id={1};Password={2};",
            //                crServerName,
            //                table.LogOnInfo.ConnectionInfo.UserID,
            //                table.LogOnInfo.ConnectionInfo.Password);
            //            databaseName = crServerName.Replace(':', '*');
            //            database = new StiOleDbDatabase(databaseName, databaseConnectionString);
            //            warningList.Add(StiWarning.GetWarningDatabase(databaseName));
            //        }

            //        bool founded = false;
            //        foreach (StiDatabase tempDataBase in stimulReport.Dictionary.Databases)
            //        {
            //            if (tempDataBase.Name == database.Name) founded = true;
            //        }
            //        if (!founded)
            //        {
            //            stimulReport.Dictionary.Databases.Add(database);
            //        }
            //        htDataBaseNames[table.LogOnInfo.ConnectionInfo.DatabaseName] = databaseName;
            //        #endregion

            //        htTableNameToDatabase[table.Name] = database;
            //        htTableNameToDatabase["database:" + crDatabaseName] = database;

            //        log.WriteNode("Database: ", (crDatabaseName == crServerName ? crDatabaseName : crServerName + "." + crDatabaseName));
            //    }
            //    else
            //    {
            //        htTableNameToDatabase[table.Name] = htTableNameToDatabase["database:" + crDatabaseName];
            //    }
            //    //log.WriteNode("Database: ", (crDatabaseName == crServerName ? crDatabaseName : crServerName + "." + crDatabaseName));
            //}
            #endregion

            #region for CrystalReport v11 managed 2.7
            foreach (Table table in crystalReport.Database.Tables)
            {
                #region Get DataBase name
                string DataBaseName = table.LogOnInfo.ConnectionInfo.DatabaseName;
                string ServerName = table.LogOnInfo.ConnectionInfo.ServerName;
                string DataBaseDll = null;
                string QEDataBaseName = null;
                string QEDataBaseType = null;
                string QEServerDescription = null;
                Hashtable htLogon = new Hashtable();

                foreach (NameValuePair2 nameValue in table.LogOnInfo.ConnectionInfo.Attributes.Collection)
                {
                    #region Get Connection Info Attributes
                    switch (nameValue.Name as string)
                    {
                        case "Database DLL":
                            DataBaseDll = (string)nameValue.Value;
                            break;

                        case "QE_DatabaseName":
                            QEDataBaseName = (string)nameValue.Value;
                            break;

                        case "QE_DatabaseType":
                            QEDataBaseType = (string)nameValue.Value;
                            break;

                        case "QE_LogonProperties":
                            DbConnectionAttributes logonAttributes = (DbConnectionAttributes)nameValue.Value;
                            foreach (NameValuePair2 nameValue2 in logonAttributes.Collection)
                            {
                                string name = (nameValue2.Name as string).Trim();
                                htLogon[name] = nameValue2.Value;
                            }
                            break;

                        case "QE_ServerDescription":
                            QEServerDescription = (string)nameValue.Value;
                            break;
                    }
                    #endregion
                }

                if ((DataBaseName == null) || (DataBaseName.Length == 0)) DataBaseName = QEDataBaseName;
                if ((DataBaseName == null) || (DataBaseName.Length == 0)) DataBaseName = ServerName;
                if ((DataBaseName == null) || (DataBaseName.Length == 0)) DataBaseName = QEServerDescription;
                if ((DataBaseName == null) || (DataBaseName.Length == 0)) DataBaseName = table.Name;
                #endregion

                // A DataSet of ADO.NET or a file of field definitions: the application gives the data at run time
                var applicationData = GetApplicationDataName(table, DataBaseDll, QEDataBaseType, ServerName, htLogon);

                StiDatabase database = null;
                if (applicationData == null && htDataBaseNames[DataBaseName] == null)
                {
                    #region Make new database
                    string databaseName = DataBaseName;
                    string databaseConnectionString = null;
                    string provider = htLogon["Provider"] as string ?? "Unknown";
                    switch (GetConnectionType(DataBaseDll, QEDataBaseType, provider))
                    {
                        case ConnectionAccess:
                            // DAO reads Access and also text files, which are not a database of Access
                            if (string.Equals(htLogon["Database Type"] as string, "Text",
                                StringComparison.OrdinalIgnoreCase))
                                break;

                            databaseName = System.IO.Path.GetFileName(ServerName).Replace('.', '_');
                            database = new StiMSAccessDatabase(databaseName, GetAccessConnectionString(
                                htLogon["Provider"] as string, ServerName, table.LogOnInfo.ConnectionInfo.UserID));
                            break;

                        case ConnectionOracle:
                            database = new StiOracleDatabase(databaseName, GetOracleConnectionString(
                                ServerName, table.LogOnInfo.ConnectionInfo.UserID));
                            break;

                        case ConnectionXBase:
                            // A table is a file, the database is its folder: the folder reads every file as a table
                            var folder = System.IO.Path.GetDirectoryName(ServerName) ?? string.Empty;
                            databaseName = StiNameValidator.CorrectName(System.IO.Path.GetFileName(folder));
                            database = new StiDBaseDatabase(databaseName, folder);
                            break;

                        case "OLE DB (ADO)":
                            if (IsSqlServerProvider(provider))
                            {
                                databaseName = DataBaseName;
                                database = new StiSqlDatabase(databaseName, GetSqlServerConnectionString(
                                    ServerName, DataBaseName, htLogon, table.LogOnInfo.ConnectionInfo.UserID));
                                break;
                            }

                            if (provider == "SQLOLEDB")
                            {
                                databaseConnectionString = string.Format(
                                    "Provider={0};Server={1};Database={2};User Id={3};Password={4};",
                                    provider,
                                    ServerName,
                                    DataBaseName,
                                    table.LogOnInfo.ConnectionInfo.UserID,
                                    table.LogOnInfo.ConnectionInfo.Password);
                                databaseName = DataBaseName;
                            }
                            else
                            {
                                databaseConnectionString = string.Format(
                                    "Provider={0};Data Source={1};User Id={2};Password={3};",
                                    provider,
                                    ServerName,
                                    table.LogOnInfo.ConnectionInfo.UserID,
                                    table.LogOnInfo.ConnectionInfo.Password);
                                databaseName = System.IO.Path.GetFileName(ServerName).Replace('.', '_');
                            }
                            database = new StiOleDbDatabase(databaseName, databaseConnectionString);
                            //DataBaseName = databaseName;
                            break;

                        case "ODBC (RDO)":
                            databaseName = DataBaseName;
                            database = new StiOdbcDatabase(databaseName, GetOdbcConnectionString(
                                ServerName, htLogon, table.LogOnInfo.ConnectionInfo.UserID));
                            break;

                        case "ADO.NET":
                        case "ADO.NET (XML)":
                            // A schema in the file of the DataSet, a file of XML is the data itself
                            var filePath = htLogon["File Path"] as string ?? string.Empty;
                            databaseName = System.IO.Path.GetFileName(ServerName).Replace('.', '_');
                            database = filePath.EndsWith(".xsd", StringComparison.OrdinalIgnoreCase)
                                ? new StiXmlDatabase(databaseName, filePath, string.Empty)
                                : new StiXmlDatabase(databaseName, string.Empty, filePath);
                            break;

                        case "XML":
                            string dataPath = string.Empty;
                            string schemaPath = string.Empty;
                            if (htLogon.ContainsKey("Local XML File")) dataPath = (string)htLogon["Local XML File"];
                            if (htLogon.ContainsKey("Local Schema File")) schemaPath = (string)htLogon["Local Schema File"];
                            if (string.IsNullOrEmpty(dataPath)) dataPath = htLogon["Http(s) XML URL"] as string;
                            if (string.IsNullOrEmpty(schemaPath)) schemaPath = htLogon["Http(s) Schema URL"] as string;
                            databaseName = System.IO.Path.GetFileName(ServerName).Replace('.', '_');
                            database = new StiXmlDatabase(
                                databaseName,
                                schemaPath,
                                dataPath);
                            break;

                        //    //database SQL
                        //    if ((crServerName != crDatabaseName) && (table.Location.ToLower().IndexOf(".dbo.") != -1))
                        //    {
                        //        databaseConnectionString = string.Format(
                        //            "Server={0};Database={1};User ID={2};Password={3};Trusted_Connection=True;",
                        //            crServerName,
                        //            crDatabaseName,
                        //            table.LogOnInfo.ConnectionInfo.UserID,
                        //            table.LogOnInfo.ConnectionInfo.Password);
                        //        databaseName = crDatabaseName;
                        //        database = new StiSqlDatabase(databaseName, databaseConnectionString);
                        //    }
                    }
                    if (database == null)
                    {
                        databaseConnectionString = string.Format(
                            "Provider=Unknown;Data Source={0};User Id={1};Password={2};",
                            ServerName,
                            table.LogOnInfo.ConnectionInfo.UserID,
                            table.LogOnInfo.ConnectionInfo.Password);
                        databaseName = System.IO.Path.GetFileName(ServerName).Replace('.', '_');
                        database = new StiOleDbDatabase(databaseName, databaseConnectionString);
                        warningList.Add(StiWarning.GetWarningDatabase(databaseName));
                    }
                    #endregion

                    #region Add database to dictionary
                    bool founded = false;
                    foreach (StiDatabase tempDataBase in stimulReport.Dictionary.Databases)
                    {
                        if (tempDataBase.Name == databaseName) founded = true;
                    }
                    if (!founded)
                    {
                        stimulReport.Dictionary.Databases.Add(database);
                    }
                    htDataBaseNames[DataBaseName] = DataBaseName;
                    #endregion

                    htTableNameToDatabase[table.Name] = database;
                    htTableNameToDatabase["database:" + DataBaseName] = database;
                    log.WriteNode("Database: ", DataBaseName);
                }
                else if (applicationData == null)
                {
                    database = (StiDatabase)htTableNameToDatabase["database:" + DataBaseName];
                    htTableNameToDatabase[table.Name] = database;
                }

                #region Make DataSource
                StiDataSource dataSource = null;
                if (applicationData != null)
                {
                    dataSource = new StiDataTableSource(applicationData, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiOracleDatabase)
                {
                    dataSource = new StiOracleSource(database.Name, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiMSAccessDatabase)
                {
                    dataSource = new StiMSAccessSource(database.Name, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiDBaseDatabase)
                {
                    var nameInSource = $"{database.Name}.{System.IO.Path.GetFileNameWithoutExtension(ServerName)}";
                    dataSource = new StiDataTableSource(nameInSource, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiOleDbDatabase)
                {
                    dataSource = new StiOleDbSource(database.Name, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiXmlDatabase)
                {
                    string nameInSource = database.Name + "." + table.Name;
                    dataSource = new StiDataTableSource(nameInSource, GetDataSourceName(table.Name), table.Name);
                }
                else if (database is StiOdbcDatabase)
                {
                    dataSource = new StiOdbcSource(database.Name, GetDataSourceName(table.Name), table.Name);
                }
                else
                {
                    dataSource = new StiSqlSource(database.Name, GetDataSourceName(table.Name), table.Name);
                }

                var sqlSource = dataSource as StiSqlSource;
                if (sqlSource != null)
                    AddSqlCommand(sqlSource, table);

                foreach (DatabaseFieldDefinition field in table.Fields)
                {
                    //dataSource.Columns.Add(FieldNameCorrection(field.Name), field.Name, typeof(object));
                    var column = new StiDataColumn(field.Name, CreateColumnName(dataSource, field.Name), field.Name,
                        ConvertType(field.ValueType));
                    dataSource.Columns.Add(column);
                }

                //stimulReport.Dictionary.DataSources.Add(dataSource);
                bool founded2 = false;
                // A table which reads the same as a table of the page before is that source; every subreport has
                // its own Command with another query, one source of the name lost their columns. A subreport gets
                // its own source even for the same query: a subreport in a band of a data band read the source of
                // that band to the end, and the band printed one row (G1051, G1042, G1549)
                var query = GetTableQuery(table);
                foreach (StiDataSource tempDataSource in stimulReport.Dictionary.DataSources)
                {
                    string tempQuery;
                    if (!isSubReport && tempDataSource.Alias == table.Name &&
                        dataSourceQueries.TryGetValue(tempDataSource, out tempQuery) && tempQuery == query)
                    {
                        founded2 = true;
                        dataSource.Name = tempDataSource.Name;
                        StiCrystalNameTable.MergeColumns(tempDataSource, dataSource);
                        break;
                    }
                }
                if (!founded2 && stimulReport.Dictionary.DataSources[dataSource.Name] != null)
                    dataSource.Name = CreateMemberName(table.Name);

                if (!founded2)
                {
                    dataSourceQueries[dataSource] = query;
                    stimulReport.Dictionary.DataSources.Add(dataSource);
                    log.WriteNode("Datasource: ", dataSource.Name);
                }
                dataSourcesOnThisPage.Add(dataSource);

                htTableNameToDataSource[table.Name] = dataSource;
                #endregion
            }
            #endregion

            log.CloseNode();

            #endregion

            #region DataSources for v9 and v10
            //log.OpenNode("Data Sources");
            //htTableNameToDataSource = new Hashtable();
            //foreach (Table table in crystalReport.Database.Tables)
            //{
            //    string dataName = (string)htDataBaseNames[table.LogOnInfo.ConnectionInfo.DatabaseName];
            //    if (dataName == null) dataName = string.Empty;

            //    StiSqlSource dataSource = null;
            //    if ((htTableNameToDatabase[table.Name] as StiOleDbDatabase) != null)
            //    {
            //        dataSource = new StiOleDbSource(dataName, StiNameValidator.CorrectName(table.Name), table.Name);
            //    }
            //    else
            //    {
            //        dataSource = new StiSqlSource(dataName, StiNameValidator.CorrectName(table.Name), table.Name);
            //    }
            //    if (StiNameValidator.CorrectName(table.Name) == table.Name)
            //    {
            //        dataSource.SqlCommand = string.Format("select * from {0}", table.Name);
            //    }
            //    else
            //    {
            //        dataSource.SqlCommand = string.Format("select * from \"{0}\"", table.Name);
            //    }

            //    foreach (DatabaseFieldDefinition field in table.Fields)
            //    {
            //        //dataSource.Columns.Add(FieldNameCorrection(field.Name), field.Name, typeof(object));
            //        StiDataColumn column = new StiDataColumn(field.Name, FieldNameCorrection(field.Name), field.Name, typeof(object));
            //        dataSource.Columns.Add(column);
            //    }

            //    //stimulReport.Dictionary.DataSources.Add(dataSource);
            //    bool founded = false;
            //    foreach (StiDataSource tempDataSource in stimulReport.Dictionary.DataSources)
            //    {
            //        if (tempDataSource.Name == dataSource.Name) founded = true;
            //    }
            //    if (!founded)
            //    {
            //        stimulReport.Dictionary.DataSources.Add(dataSource);
            //    }

            //    htTableNameToDataSource[table.Name] = dataSource;
            //    log.WriteNode("Data Source: ", table.Name);
            //}
            //log.CloseNode();
            #endregion

            #region DataRelations
            log.OpenNode("Data Relations");
            htDataSourceParent = new Hashtable();
            var pageRelations = new List<StiDataRelation>();
            foreach (TableLink link in crystalReport.Database.Links)
            {
                // The table of "one" is the parent, the link of Crystal may go from it (Customer -> Orders)
                var sourceFields = link.SourceFields.Cast<DatabaseFieldDefinition>().Select(f => f.Name).ToList();
                var destinationFields = link.DestinationFields.Cast<DatabaseFieldDefinition>()
                    .Select(f => f.Name).ToList();
                var sourceParent = StiCrystalTableLinks.IsSourceParent(link.SourceTable.Name, sourceFields,
                    link.DestinationTable.Name, destinationFields);
                var parentTable = sourceParent ? link.SourceTable : link.DestinationTable;
                var childTable = sourceParent ? link.DestinationTable : link.SourceTable;

                StiDataRelation relation = new StiDataRelation();
                relation.Alias = string.Format("{0} to {1}", childTable.Name, parentTable.Name);
                relation.ParentSource = (StiDataSource)htTableNameToDataSource[parentTable.Name];
                relation.ParentColumns = (sourceParent ? sourceFields : destinationFields).ToArray();
                relation.ChildSource = (StiDataSource)htTableNameToDataSource[childTable.Name];
                relation.ChildColumns = (sourceParent ? destinationFields : sourceFields).ToArray();
                relation.Name = CreateRelationName(relation, parentTable.Name);
                relation.NameInSource = relation.Name;
                stimulReport.Dictionary.Relations.Add(relation);
                htDataSourceParent[relation.ParentSource] = relation.ParentSource;
                pageRelations.Add(relation);

                log.WriteNode("Data Relation: ", parentTable.Name);
            }
            log.CloseNode();
            #endregion

            #region Prepare table for convert relations
            mainDataSource = null;
            htDataSourceToNameWithRelation = new Hashtable();

            // A table without used fields is not in the query of Crystal, the main source and the paths of the fields
            // start from the last table which the report reads
            var unusedSources = GetUnusedSources(crystalReport, pageRelations);
            var usedParents = new HashSet<StiDataSource>(pageRelations
                .Where(r => !unusedSources.Contains(r.ChildSource))
                .Select(r => r.ParentSource));

            //foreach (StiDataSource dataSource in stimulReport.Dictionary.DataSources)
            foreach (StiDataSource dataSource in dataSourcesOnThisPage)
            {
                if (!usedParents.Contains(dataSource) && !unusedSources.Contains(dataSource))
                {
                    if (mainDataSource == null)
                    {
                        mainDataSource = dataSource;
                    }
                    MakeTableNameRecursive(dataSource, dataSource.Name);
                }
            }

            // A table of a subreport which repeats a table of the report is a copy outside the dictionary and has no
            // relations, so its parent tables are not reached; their fields were written without the source
            foreach (StiDataSource dataSource in dataSourcesOnThisPage)
            {
                if (!htDataSourceToNameWithRelation.ContainsKey(dataSource))
                    MakeTableNameRecursive(dataSource, dataSource.Name, keepNamed: true);
            }

            htFieldNameConversion = new Hashtable();
            foreach (Table table in crystalReport.Database.Tables)
            {
                StiDataSource ds = (StiDataSource)htTableNameToDataSource[table.Name];
                string dsRelationName = (string)htDataSourceToNameWithRelation[ds];
                foreach (DatabaseFieldDefinition field in table.Fields)
                {
                    string fieldNameCR = field.TableName + "." + field.Name;
                    string fieldNameSR = dsRelationName + GetColumnName(ds, field.Name);
                    htFieldNameConversion[fieldNameCR] = fieldNameSR;

                    resolver.AddReference(fieldNameCR, new StiCrystalReference(fieldNameSR, ConvertType(field.ValueType))
                    {
                        DataSourceName = ds.Name,
                        ColumnName = GetColumnName(ds, field.Name)
                    });
                }
            }
            #endregion

            #region SortFields
            log.OpenNode("Sort Fields");
            ArrayList sortFieldsArray = new ArrayList();
            foreach (SortField field in crystalReport.DataDefinition.SortFields)
            {
                string fieldNameCR = field.Field.FormulaName.Substring(1, field.Field.FormulaName.Length - 2);
                string fieldNameSR = (string)htFieldNameConversion[fieldNameCR];
                if (fieldNameSR != null)
                {
                    string[] parts = fieldNameSR.Split(new char[] { '.' });
                    if (parts.Length > 1)
                    {
                        for (int indexPart = 0; indexPart < parts.Length - 1; indexPart++)
                        {
                            foreach (StiDataRelation relation in stimulReport.Dictionary.Relations)
                            {
                                if (parts[indexPart] == relation.Name)
                                {
                                    parts[indexPart] = relation.NameInSource;
                                    break;
                                }
                            }
                        }
                    }
                    string sortDirection = "ASC";
                    if (field.SortDirection == SortDirection.DescendingOrder)
                    {
                        sortDirection = "DESC";
                    }
                    parts[0] = sortDirection;
                    for (int indexPart = 0; indexPart < parts.Length; indexPart++)
                    {
                        sortFieldsArray.Add(parts[indexPart]);
                    }
                }
                log.WriteNode("Sort Field: ", fieldNameCR);
            }
            if (sortFieldsArray.Count > 0)
            {
                sortFields = new string[sortFieldsArray.Count];
                for (int indexField = 0; indexField < sortFieldsArray.Count; indexField++)
                {
                    sortFields[indexField] = (string)sortFieldsArray[indexField];
                }
            }
            log.CloseNode();
            #endregion

            //textConversion = new DictionaryEntry[htFieldNameConversion.Count];
            //htFieldNameConversion.CopyTo(textConversion, 0);
            textConversion = new Hashtable(htFieldNameConversion);
            flagTextConversionSorted = false;

            #region Fields
            htVariableConversion = new Hashtable();

			log.OpenNode("Formula Fields");
            foreach (FormulaFieldDefinition formula in crystalReport.DataDefinition.FormulaFields)
            {
                string formulaName = formula.FormulaName;
                if (formulaName != null && formulaName.Trim().Length > 0)
                {
                    formulaName = formulaName.Substring(1, formulaName.Length - 2);
                    string formulaNameNormalized = CreateMemberName(formulaName.Substring(1));
                    string value = formula.Text != null ? ReplaceFieldsAndVariables(formula.Text) : string.Empty;
                    value = value.Replace("\r", "");

                    StiVariable variable = new StiVariable("Formula Fields");
                    variable.Name = formulaNameNormalized;
                    variable.Alias = formulaName.Substring(1);
                    variable.Type = typeof(string);
                    variable.ReadOnly = true;
                    variable.Value = value.Replace("\n", " ");
                    stimulReport.Dictionary.Variables.Add(variable);

                    AddFormulaField(formulaName, formula.Text ?? string.Empty, variable, ConvertType(formula.ValueType),
                        GetNullsAsDefault(crystalReport, formula), IsBasicFormula(formula));
                    formulaFields[formulaName].IsUnused = formula.UseCount == 0;

                    //htVariableConversion.Add(formulaName, ReplaceSymbols(formulaName));
                    htVariableConversion[formulaName] = formulaNameNormalized;
                    textConversion[formulaName] = formulaNameNormalized; 

                    log.WriteNode("Formula Field: ", formulaName);
                }
            }
            log.CloseNode();

            log.OpenNode("Running Total Fields");
            foreach (RunningTotalFieldDefinition formula in crystalReport.DataDefinition.RunningTotalFields)
            {
                string formulaName = formula.FormulaName;
                if (formulaName != null && formulaName.Trim().Length > 0)
                {
                    formulaName = formulaName.Substring(1, formulaName.Length - 2);
                    string formulaNameNormalized = CreateMemberName(formulaName.Substring(1));
                    string value = formula.SummarizedField.FormulaName != null ? formula.SummarizedField.FormulaName : string.Empty;
                    value = value.Substring(1, value.Length - 2);
                    //value = ReplaceFieldsAndVariables(value.Replace("\r", "").Replace("\n", ""));
                    string stValue = value.Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ");
                    bool flag = true;
                    var isCount = formula.Operation == SummaryOperation.Count ||
                        formula.Operation == SummaryOperation.DistinctCount;
                    var fieldType = ConvertType(formula.SummarizedField.ValueType);
                    var isNumber = fieldType == typeof(int) || fieldType == typeof(double) ||
                        fieldType == typeof(decimal);
                    if (htFieldNameConversion.ContainsKey(stValue) && (isCount || isNumber))
                    {
                        // Sum of a text column failed the whole report with a FormatException on the start: G3195
                        // counts the staff by Count of a text field
                        value = (string)htFieldNameConversion[stValue];
                        var source = value.Substring(0, value.IndexOf('.'));
                        value = isCount
                            ? "(decimal)Totals.Count(" + source + ")"
                            : "Totals.Sum(" + source + ", " + value + ")";
                    }
                    else
                    {
                        value = (string)textConversion[stValue];
                        value = "Totals.Sum(" + value + ")";
                        flag = false;
                    }

                    StiVariable variable = new StiVariable("RunningTotal Fields");
                    variable.Name = formulaNameNormalized;
                    variable.Alias = formulaName.Substring(1);
                    if (flag)
                    {
                        //Totals.Sum returns decimal, Totals.Count is cast to it
                        variable.Type = typeof(decimal);
                        variable.ReadOnly = true;
                        variable.InitBy = StiVariableInitBy.Expression;
                    }
                    else
                    {
                        // The total of a formula is calculated in the texts by its running expression; the code of a
                        // string variable with the value Totals.Sum(...) turns the totals into a broken literal
                        variable.ReadOnly = false;
                        variable.InitBy = StiVariableInitBy.Value;
                        variable.Type = typeof(string);
                        value = string.Empty;
                    }
                    variable.Value = value;
                    stimulReport.Dictionary.Variables.Add(variable);

                    if (flag)
                        resolver.AddReference(formulaName, new StiCrystalReference(variable.Name, variable.Type));

                    AddRunningTotal(formulaName, formula, variable.Name);

                    //htVariableConversion.Add(formulaName, ReplaceSymbols(formulaName));
                    htVariableConversion[formulaName] = formulaNameNormalized;
                    textConversion[formulaName] = formulaNameNormalized; 

                    log.WriteNode("Running Total: ", formulaName);
                }
            }
            log.CloseNode();

            log.OpenNode("Parameter Fields");
            if (!isSubReport)
                CollectLinkedParameters(crystalReport);

            foreach (ParameterFieldDefinition parameter in crystalReport.DataDefinition.ParameterFields)
            {
                StiVariable variable = new StiVariable("ParameterField");
                string parameterName = GetParameterVariableName(parameter.ParameterFieldName);
                variable.Name = parameterName;
                variable.Alias = parameter.ParameterFieldName;
                switch (parameter.ParameterValueKind)
                {
                    case ParameterValueKind.BooleanParameter:
                        variable.Type = typeof(bool);
                        break;
                    case ParameterValueKind.DateParameter:
                    case ParameterValueKind.DateTimeParameter:
                    case ParameterValueKind.TimeParameter:
                        variable.Type = typeof(DateTime);
                        break;
                    case ParameterValueKind.NumberParameter:
                        variable.Type = typeof(double);
                        break;
                    case ParameterValueKind.StringParameter:
                        variable.Type = typeof(string);
                        break;
                    default:
                        variable.Type = typeof(string);
                        break;
                }
                variable.ReadOnly = false;
                variable.InitBy = StiVariableInitBy.Value;
                variable.RequestFromUser = !linkedParameters.Contains(parameterName);
                //variable.Value = string.Empty;
                stimulReport.Dictionary.Variables.Add(variable);

                var referenceName = GetLinkedParameterSource(variable) ?? parameterName;
                var parameterReference = new StiCrystalReference(referenceName, variable.Type);
                if (parameter.DiscreteOrRangeKind == DiscreteOrRangeKind.RangeValue)
                {
                    variable.Type = GetRangeType(variable.Type);
                    parameterReference.IsRange = true;
                }

                else if (parameter.EnableAllowMultipleValue)
                {
                    variable.Type = GetListType(variable.Type);
                    parameterReference.IsMultiValue = true;
                }

                resolver.AddReference("?" + parameter.ParameterFieldName, parameterReference);
                ApplyParameterValues(variable, parameter);

                //htVariableConversion.Add("?" + parameter.ParameterFieldName, parameterName);
                htVariableConversion["?" + parameter.ParameterFieldName] = referenceName;

                log.WriteNode("Parameter Field: ", parameterName);
            }
            log.CloseNode();

            AddRangeToHashtable(textConversion, htVariableConversion);
            flagTextConversionSorted = false;

            #endregion

            //textConversion = new DictionaryEntry[htFieldNameConversion.Count + htVariableConversion.Count];
            //htFieldNameConversion.CopyTo(textConversion, 0);
            //htVariableConversion.CopyTo(textConversion, htFieldNameConversion.Count);

            #region Groups conditions
            groupFields = new ArrayList();
            foreach (Group group in crystalReport.DataDefinition.Groups)
            {
                DictionaryEntry dicEntry = new DictionaryEntry();
                if (group != null)
                {
                    if (group.ConditionField.Kind == FieldKind.DatabaseField)
                    {
                        //string field = FieldNameCorrection(group.ConditionField.FormulaName.Substring(1, group.ConditionField.FormulaName.Length - 2));
                        string field = group.ConditionField.FormulaName.Substring(1, group.ConditionField.FormulaName.Length - 2);
                        dicEntry.Key = field;
                        //dicEntry.Value = "{" + (string)htFieldNameConversion[field] + "}";
                        dicEntry.Value = null;
                        groupFields.Add(dicEntry);
                        continue;
                    }
                    else if (group.ConditionField.Kind == FieldKind.FormulaField)
                    {
                        string field = group.ConditionField.FormulaName.Substring(1, group.ConditionField.FormulaName.Length - 2);
                        dicEntry.Key = field;
                        //dicEntry.Value = "{" + (string)htFieldNameConversion[field] + "}";
                        dicEntry.Value = null;
                        groupFields.Add(dicEntry);
                        continue;
                    }
                }
                dicEntry.Key = null;
                dicEntry.Value = null;
                groupFields.Add(dicEntry);
            }
            groupFieldsCounter = 0;
            #endregion

            #region Subreports
            if (!isSubReport)
            {
                subreportsList = new ArrayList();
                fittedSubreportPages.Clear();
                if ((crystalReport.Subreports != null) && (crystalReport.Subreports.Count > 0))
                {
                    for (int indexSubreport = 0; indexSubreport < crystalReport.Subreports.Count; indexSubreport++)
                    {
                        subreportsList.Add(crystalReport.Subreports[indexSubreport].Name);
                    }
                }
            }
            #endregion

            summaryFieldsList = new ArrayList();

            log.OpenNode("Bands");
            AddBands(page, crystalReport, mainDataSource, log);
            log.CloseNode();

            resolver.MainDataBand = page.Components.OfType<StiDataBand>().FirstOrDefault()?.Name;
            ApplyPendingTranslations();

            #region Fill SummaryFields with GroupBands names
            // The group of a summary is found by its field and its period: G2508 groups by the quarter, the month
            // and the week of one date, and the first group by the field took all the summaries
            foreach (DictionaryEntry entry in summaryFieldsList)
            {
                var group = (Tuple<string, string>)entry.Value;
                var groupBand = resolver.ResolveGroupBand(group.Item1, group.Item2);
                var text = entry.Key as StiText;
                if (groupBand == null || text == null)
                    continue;

                text.Text = text.Text.Value.Replace("{},", groupBand + ",").Replace(",)}", ")}");
            }
            #endregion

            stimulReport.Info.ForceDesigningMode = true;
            page.DockToContainer();
            page.Correct();
            stimulReport.Info.ForceDesigningMode = false;

        }

        private void AddBands(StiPage page, ReportDocument crystalReport, StiDataSource mainDataSource, IStiTreeLog log)
		{
			double bandPosition = 0;
            var hasRecordSelection = false;
            for (int sectionIndex = 0; sectionIndex < crystalReport.ReportDefinition.Sections.Count; sectionIndex++)
			{
                Section section = crystalReport.ReportDefinition.Sections[sectionIndex];
                int subSectionIndex = GetSubSectionIndex(section);

				StiBand band = TypeSection(section);
				if (band != null)
				{
                    if (band is StiGroupHeaderBand || band is StiGroupFooterBand)
                    {
                        int subGroupIndex = GetSubSectionIndex(section, true);
                        bool nextSect = CheckNextSectionIsSecondPart(sectionIndex, crystalReport) || subSectionIndex > 0;
                        band.Name = CheckComponentsNames(string.Format("{0}{1}{2}", band.Name, subGroupIndex + 1, nextSect ? "" + (char)((int)'a' + subSectionIndex) : ""));
                    }
                    else
                    {
                        band.Name = CheckComponentsNames(string.Format("{0}{1}", band.Name, subSectionIndex + 1));
                    }

                    band.Height = section.Height * unit;
                    band.Brush = new StiSolidBrush(section.SectionFormat.BackgroundColor);

                    band.Parent = page;
                    band.Page = page;
					band.Top = bandPosition;
                    if (section.SectionFormat.EnableNewPageBefore)
                    {
                        if ((band as IStiPageBreak) != null)
                        {
                            (band as IStiPageBreak).NewPageBefore = true;
                            (band as IStiPageBreak).SkipFirst = false;
                        }
                    }
                    if (section.SectionFormat.EnableNewPageAfter)
                    {
                        if ((band as IStiPageBreak) != null) (band as IStiPageBreak).NewPageAfter = true;
                    }
                    if (section.SectionFormat.EnablePrintAtBottomOfPage)
                    {
                        if ((band as IStiPrintAtBottom) != null) (band as IStiPrintAtBottom).PrintAtBottom = true;
                    }

					//bandPosition += band.Height + 2;
                    bandPosition += band.Height;

					if ((band is StiDataBand) && (mainDataSource != null))
					{
						StiDataBand dataBand = band as StiDataBand;
						dataBand.DataSourceName = mainDataSource.Name;
						dataBand.Sort = sortFields;

                            if (!hasRecordSelection)
                            {
                                AddRecordSelection(dataBand, crystalReport.RecordSelectionFormula);
                                hasRecordSelection = true;
                            }
					}
                    if (band is StiGroupHeaderBand || band is StiGroupFooterBand || band is StiDataBand)
                    {
                        //bool needChild = false;
                        if (subSectionIndex == 0)
                        {
                            string groupKey = null;
                            string groupPeriod = null;
                            var groupBand = band;

                            if (band is StiGroupHeaderBand)
                            {
                                #region Set condition
                                int conditionIndex = GetSubSectionIndex(section, true);
                                if (conditionIndex < groupFields.Count)
                                {
                                    StiGroupHeaderBand groupHeaderBand = band as StiGroupHeaderBand;
                                    groupHeaderBand.SortDirection = StiGroupSortDirection.Ascending;
                                    DictionaryEntry de = (DictionaryEntry)groupFields[conditionIndex];
                                    string field = "{}";
                                    if (de.Key != null)
                                    {
                                        if (htFieldNameConversion[(string)de.Key] != null)
                                        {
                                            field = "{" + (string)htFieldNameConversion[(string)de.Key] + "}";
                                        }
                                        else if (htVariableConversion[(string)de.Key] != null)
                                        {
                                            field = "{" + (string)htVariableConversion[(string)de.Key] + "}";
                                        }
                                        else
                                        {
                                            field = (string)de.Key;
                                        }
                                    }
                                    groupHeaderBand.Condition.Value = field;
                                    ApplyGroupOptions(groupHeaderBand, crystalReport, conditionIndex);
                                    if (de.Key != null)
                                    {
                                        var groups = crystalReport.DataDefinition.Groups;
                                        groupKey = (string)de.Key;
                                        groupPeriod = conditionIndex < groups.Count
                                            ? GetGroupPeriod(groups[conditionIndex])
                                            : null;

                                        AddChartGroup(conditionIndex, groupHeaderBand.Condition.Value,
                                            GetChartGroupType(groups, conditionIndex, groupKey));
                                    }
                                    groupFieldsCounter = conditionIndex + 1;
                                }
                                #endregion
                            }

                            if (CheckNextSectionIsSecondPart(sectionIndex, crystalReport))
                            {
                                StiChildBand child = new StiChildBand();
                                child.Name = band.Name;
                                child.Height = band.Height;
                                child.Brush = band.Brush;
                                child.Parent = band.Parent;
                                child.Page = band.Page;
                                child.Top = band.Top;
                                // Crystal suppresses the sections of an area independently:
                                // a hidden first section doesn't hide the next ones
                                child.PrintIfParentDisabled = true;

                                band.Height = 0;
                                band.Brush = new StiEmptyBrush();
                                band.Name = CheckComponentsNames(band.Name.Substring(0, band.Name.Length - 1));
                                page.Components.Add(band);
                                band = child;
                            }

                            // The group is added after the header takes its name: the name with the letter of
                            // the section goes to the child band, and a summary over a child band doesn't compile
                            if (groupKey != null)
                                resolver.AddGroupBand(groupKey, groupBand.Name, groupPeriod);
                        }
                        else
                        {
                            StiChildBand child = new StiChildBand();
                            child.Name = band.Name;
                            child.Height = band.Height;
                            child.Brush = band.Brush;
                            child.Parent = band.Parent;
                            child.Page = band.Page;
                            child.Top = band.Top;
                            // Crystal suppresses the sections of an area independently:
                            // a hidden first section doesn't hide the next ones
                            child.PrintIfParentDisabled = true;

                            // The options of the section are taken from the band before the child replaces it
                            if ((band as IStiPageBreak) != null)
                            {
                                child.NewPageBefore = (band as IStiPageBreak).NewPageBefore;
                                child.SkipFirst = (band as IStiPageBreak).SkipFirst;
                            }
                            if ((band as IStiPageBreak) != null) child.NewPageAfter = (band as IStiPageBreak).NewPageAfter;
                            if ((band as IStiPrintAtBottom) != null) child.PrintAtBottom = (band as IStiPrintAtBottom).PrintAtBottom;

                            band = child;
                        }
                    }

                    //band.Enabled = !section.SectionFormat.EnableSuppress;
                    var area = GetArea(crystalReport, section);
                    ApplySectionSuppress(band, section, area);

					page.Components.Add(band);
                    ApplyAreaFormat(band, section, area);

                    log.OpenNode(band.Name);

					AddComponent(band, section, log);

                    log.CloseNode();
				}
			}
		}

        /// <summary>
        /// Crystal keeps the options of a group on its areas, not on the sections: the area of a group header repeats
        /// the header on every page, keeps the group together and starts a new page before the group, the area of a
        /// group footer prints the footer at the bottom of the page and starts a new page after it. An area with
        /// several sections becomes an empty master band with child bands, so the options of the group go to the
        /// master band, the page break before to the first band and the page break after to the last one. The flags
        /// of the other areas are the defaults of Crystal (NewPageBefore of the report header, PrintAtBottom of the
        /// page footer) and are skipped. The band must already be on the page: a child band finds its master there.
        /// </summary>
        private static void ApplyAreaFormat(StiBand band, Section section, Area area)
        {
            if (area == null || area.Sections.Count == 0)
                return;

            var format = area.AreaFormat;
            var master = (band as StiChildBand)?.GetMaster() ?? band;
            var isFirst = area.Sections[0].Name == section.Name;
            var isLast = area.Sections[area.Sections.Count - 1].Name == section.Name;

            switch (area.Kind)
            {
                case AreaSectionKind.GroupHeader:
                    if (StiCrystalVersion.Loaded.Major >= StiCrystalVersion.Crystal2008 &&
                        master is StiGroupHeaderBand header)
                        ApplyGroupFormat(header, format);

                    if (isFirst && format.EnableNewPageBefore)
                        SetNewPageBefore(master);

                    break;

                case AreaSectionKind.GroupFooter:
                case AreaSectionKind.ReportFooter:
                    if (format.EnablePrintAtBottomOfPage)
                    {
                        SetPrintAtBottom(master);
                        SetPrintAtBottom(band);
                    }

                    // The report footer starts a new page after it in almost every report, it is a default
                    if (area.Kind == AreaSectionKind.GroupFooter && isLast && format.EnableNewPageAfter &&
                        band is IStiPageBreak)
                        ((IStiPageBreak)band).NewPageAfter = true;

                    if (area.Kind == AreaSectionKind.ReportFooter && isFirst && format.EnableNewPageBefore)
                        SetNewPageBefore(master);

                    break;
            }
        }

        // GroupAreaFormat is absent in XI R2. Keep the type out of the caller's JIT compilation.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void ApplyGroupFormat(StiGroupHeaderBand header, AreaFormat format)
        {
            if (format is GroupAreaFormat groupFormat)
            {
                header.PrintOnAllPages |= groupFormat.EnableRepeatGroupHeader;
                header.KeepGroupTogether |= groupFormat.EnableKeepGroupTogether;
            }
        }

        private static void SetNewPageBefore(StiBand band)
        {
            var pageBreak = band as IStiPageBreak;
            if (pageBreak == null)
                return;

            pageBreak.NewPageBefore = true;
            pageBreak.SkipFirst = false;
        }

        private static void SetPrintAtBottom(StiBand band)
        {
            var printAtBottom = band as IStiPrintAtBottom;
            if (printAtBottom != null)
                printAtBottom.PrintAtBottom = true;
        }

        /// <summary>
        /// RAS codes a section by its area, its group and its index in the area. The areas of the groups count
        /// the groups by 1 and the sections by 50: 30050 is the section b of the first group footer. The other
        /// areas count the sections by 1: 24002 is the section c of the details (3127 sections of the sample of
        /// 10% follow it). Taken by 25, the sections b and c of the details of G2508 became data bands, and
        /// the engine lost the footers of the groups after them.
        /// </summary>
        private int GetSubSectionIndex(Section section, bool group = false)
        {
            var code = GetSectionCode(section);
            if (code < 0)
                return group ? -1 : 0;

            code %= 1000;
            if (section.Kind != AreaSectionKind.GroupHeader && section.Kind != AreaSectionKind.GroupFooter)
                return group ? 0 : code;

            return group ? code % 50 : code / 50;
        }

        private int GetSectionCode(Section section)
        {
            return GetRasSection(section)?.SectionCode ?? -1;
        }

        private bool CheckNextSectionIsSecondPart(int sectionIndex, ReportDocument crystalReport)
        {
            if (sectionIndex + 1 >= crystalReport.ReportDefinition.Sections.Count) return false;

            var section1 = crystalReport.ReportDefinition.Sections[sectionIndex];
            var section2 = crystalReport.ReportDefinition.Sections[sectionIndex + 1];

            var code1 = GetSectionCode(section1);
            var code2 = GetSectionCode(section2);
            if (code1 < 0 || code2 < 0 || code1 / 1000 != code2 / 1000)
                return false;

            return GetSubSectionIndex(section1, group: true) == GetSubSectionIndex(section2, group: true) &&
                GetSubSectionIndex(section1) + 1 == GetSubSectionIndex(section2);
        }

		
		private void AddComponent(StiBand band, Section section, IStiTreeLog log)
		{
			foreach (ReportObject obj in section.ReportObjects)
			{
                StiComponent comp;

                try
                {
                    comp = TypeComponent(obj);
                }
                catch (Exception ex) when (CanContinue(ex))
                {
                    RecordFailure(band.Name + "." + obj.Name, ex);
                    continue;
                }

				if (comp != null)
				{
                    comp.Name = CheckComponentsNames(obj.Name);
                    var currentFieldValue = GetCurrentFieldValue(obj, comp);
                    AddSuppressCondition(comp, GetSuppressFormula(obj), comp.Name, currentFieldValue);
                    AddFormatConditions(comp, obj, currentFieldValue);

                    if ((comp is StiVerticalLinePrimitive) || (comp is StiRectanglePrimitive))
                    {
                        StiStartPointPrimitive start = new StiStartPointPrimitive();
                        start.Left = comp.Left;
                        start.Top = comp.Top;
                        start.ReferenceToGuid = comp.Guid;
                        start.Parent = band;
                        band.Components.Add(start);
                        start.Linked = true;

                        StiEndPointPrimitive end = new StiEndPointPrimitive();
                        end.Left = comp.Right;
                        end.Top = comp.Bottom;
                        end.ReferenceToGuid = comp.Guid;
                        end.Parent = band;
                        band.Components.Add(end);
                        end.Linked = true;

                        comp.Top += band.Top;
                        comp.Parent = band.Page;
                        band.Page.Components.Add(comp);
                    }
                    else
                    {
                        comp.Parent = band;
                        band.Components.Add(comp);
                    }

                    comp.Linked = true;

                    log.WriteNode(comp.Name);
				}
			}
        }
        #endregion

        #region Get types
        private static StiBand TypeSection(Section s)
		{
			switch (s.Kind)
			{
				case AreaSectionKind.ReportHeader:
				{
                    return new StiReportTitleBand() { Name = "ReportHeader" };
				}
				case AreaSectionKind.PageHeader:
				{
                    return new StiPageHeaderBand() { Name = "PageHeader" };
				}
				case AreaSectionKind.GroupHeader:
				{
                    return new StiGroupHeaderBand() { Name = "GroupHeader" };
				}
				case AreaSectionKind.GroupFooter:
				{
                    return new StiGroupFooterBand() { Name = "GroupFooter" };
				}
				case AreaSectionKind.PageFooter:
				{
                    return new StiPageFooterBand() { Name = "PageFooter" };
				}
				case AreaSectionKind.ReportFooter:
				{
                    //return new StiFooterBand() { Name = "ReportFooter" };
                    return new StiReportSummaryBand() { Name = "ReportFooter" };
				}
				case AreaSectionKind.Detail:
				{
                    return new StiDataBand() { Name = "Details" };
				}
			}
			return null;
		}


		private StiComponent TypeComponent(ReportObject obj)
		{
			switch (obj.Kind)
			{
				case ReportObjectKind.FieldObject:
				{
					return ImportFieldObject(obj);
				}
				case ReportObjectKind.TextObject:
				{
					return ImportTextObject(obj);
				}
				case ReportObjectKind.LineObject:
				{
					return ImportLineObject(obj);
				}
				case ReportObjectKind.BoxObject:
				{
					return ImportBoxObject(obj);
				}
				case ReportObjectKind.PictureObject:
				{
					return ImportPictureObject(obj);
				}
                case ReportObjectKind.FieldHeadingObject:
                {
                    return ImportTextObject(obj);
                }
                case ReportObjectKind.SubreportObject:
                {
                    return ImportSubreportObject(obj);
                }
                case ReportObjectKind.BlobFieldObject:
                {
                    return ImportBlobFieldObject(obj);
                }
                case ReportObjectKind.CrossTabObject:
                {
                    return ImportCrossTabObject(obj);
                }
                case ReportObjectKind.ChartObject:
                {
                    return ImportChartObject(obj);
                }
				default:
				{
                    // Maps and OLAP grids: their content is not available
                    warningList.Add(StiWarning.GetWarningObject(obj.Name, obj.Kind.ToString()));
					return null;
				}						
			}
		}

        [HandleProcessCorruptedStateExceptions]
        private string TypeField(FieldObject obj, StiComponent component)
		{
            try
            {
                switch (obj.DataSource.Kind)
                {
                    case FieldKind.DatabaseField:
                        {
                            return GetDataBaseField(obj);
                        }
                    case FieldKind.FormulaField:
                        {
                            return GetFormulaField(obj);
                        }
                    case FieldKind.GroupNameField:
                        {
                            return GetGroupNameField(obj);
                        }
                    case FieldKind.ParameterField:
                        {
                            return GetParameterField(obj);
                        }
                    case FieldKind.RunningTotalField:
                        {
                            return GetRunningTotalField(obj);
                        }
                    case FieldKind.SpecialVarField:
                        {
                            return GetSpecialVarField(obj.DataSource.FormulaName,
                                obj.FieldFormat.TimeFormat.SecondFormat == SecondFormat.NumericSecond);
                        }
                    case FieldKind.SQLExpressionField:
                        {
                            return GetSQLExpressionField(obj);
                        }
                    case FieldKind.SummaryField:
                        {
                            return GetSummaryField(obj, component);
                        }
                    default:
                        {
                            return null;
                        }
                }
            }
            catch (Exception ex) when (CanContinue(ex))
            {
                RecordFailure(obj.Name, ex);
                return null;
            }
        }
        #endregion

        #region Get fields
        private string GetDataBaseField(FieldObject obj)
		{
			//string field = FieldNameCorrection(obj.DataSource.FormulaName.Substring(1, obj.DataSource.FormulaName.Length - 2));
            string field = obj.DataSource.FormulaName.Substring(1, obj.DataSource.FormulaName.Length - 2);
			return "{" + (string)htFieldNameConversion[field] + "}";
		}


		private string GetFormulaField(FieldObject obj)
		{
            // The engine gives a SQL expression field the kind of a formula field, only its name {%Name} tells it
            if (obj.DataSource.FormulaName.StartsWith("{%", StringComparison.Ordinal))
                return GetSQLExpressionField(obj);

            return "{" + ReplaceFieldsAndVariables(obj.DataSource.FormulaName.Substring(1, obj.DataSource.FormulaName.Length - 2)) + "}";
		}


		private string GetGroupNameField(FieldObject obj)
		{
            string field = string.Empty;
            string formula = obj.DataSource.FormulaName;
            int index1 = formula.IndexOf('{');
            int index2 = formula.LastIndexOf('}');
            if ((index1 != -1) && (index2 != -1))
            {
                formula = formula.Substring(index1 + 1, index2 - index1 - 1);
                //field = FieldNameCorrection(formula);
                field = formula;
            }

            // Crystal prints the start of the period of a group by a date, the value of its group condition. A group
            // by a formula has its variable as the condition, as the group header takes it; the name printed nothing
            // in 63 reports (GroupName ({@SortKey}))
            string specifiedName;
            if (specifiedGroupNames.TryGetValue(field, out specifiedName))
                return "{" + specifiedName + "}";

            var name = (string)htFieldNameConversion[field] ?? (string)htVariableConversion[field];
            var condition = GetGroupNameCondition(obj.DataSource.FormulaName);
            var period = condition != null && name != null ? GetDatePeriod(name, condition.Value) : null;
            return "{" + (period ?? name) + "}";
		}


		private string GetParameterField(FieldObject obj)
		{
			//return obj.DataSource.FormulaName;
            string field = obj.DataSource.FormulaName.Substring(1, obj.DataSource.FormulaName.Length - 2);
            return "{" + (string)htVariableConversion[field] + "}";
		}


		private string GetRunningTotalField(FieldObject obj)
		{
            return ReplaceFieldsAndVariables(obj.DataSource.FormulaName);
		}


		private static string GetSpecialVarField(string name, bool numericSecond)
		{
			switch(name)
			{
				case "PageNofM":
				{
					return "{PageNofM}";
				}
				case "FileCreationDate":
				{
					return "{ReportCreated}";
				}
				case "FileAuthor":
				{
					return "{ReportAuthor}";
				}
				case "ReportTitle":
				{
					return "{ReportAlias}";
				}
				case "ReportComents":
				{
					return "{ReportDescription}";
				}
				case "TotalPageCount":
				{
					return "{TotalPageCount}";
				}
				case "PageNumber":
				{
					return "{PageNumber}";
				}
				// Crystal numbers the records through the whole report, Line restarts in every group
				case "RecordNumber":
				{
					return "{LineThrough}";
				}
				case "GroupNumber":
				{
					return "{GroupLine}";
				}
				case "DataTime":
				{
                    if (numericSecond)
                    {
                        return "{Format(\"{0:T}\", Time)}";
                    }
                    else
                    {
                        return "{Format(\"{0:t}\", Time)}";
                    }
                }
				case "DataDate":
				{
					return "{Format(\"{0:d}\", Today)}";
                }
                case "PrintTime":
                {
                    if (numericSecond)
                    {
                        return "{Format(\"{0:T}\", Time)}";
                    }
                    else
                    {
                        return "{Format(\"{0:t}\", Time)}";
                    }
                }
                case "PrintDate":
                {
                    return "{Format(\"{0:d}\", Today)}";
                }
                case "ModificationTime":
				{
                    if (numericSecond)
                    {
                        return "{Format(\"{0:T}\", ReportChanged)}";
                    }
                    else
                    {
                        return "{Format(\"{0:t}\", ReportChanged)}";
                    }
                }
				case "ModificationDate":
				{
                    return "{Format(\"{0:d}\", ReportChanged)}";
                }
				default:
				{
					return "";
				}
			}
		}


        /// <summary>
        /// A SQL expression is calculated by the database; {%Name} in the text broke the compilation of the report.
        /// </summary>
		private string GetSQLExpressionField(FieldObject obj)
		{
            warningList.Add(StiWarning.GetWarningFormula(obj.DataSource.FormulaName,
                "The SQL expression fields are not supported"));
            return string.Empty;
		}

        /// <summary>
        /// A text object keeps its embedded fields as {name}, so a SQL expression stays there as {%Name}, which the
        /// interpretation reads as the expression %Name (the lessons of the corpus: {%Str Concatenate}).
        /// </summary>
        private string RemoveSQLExpressionFields(string text)
        {
            if (string.IsNullOrEmpty(text) || text.IndexOf("{%", StringComparison.Ordinal) < 0)
                return text;

            return Regex.Replace(text, @"\{%[^{}]*\}", match =>
            {
                warningList.Add(StiWarning.GetWarningFormula(match.Value,
                    "The SQL expression fields are not supported"));
                return string.Empty;
            });
        }


		private string GetSummaryField(FieldObject obj, StiComponent component)
		{
			//return obj.DataSource.FormulaName;
            SummaryFieldDefinition sfd = obj.DataSource as SummaryFieldDefinition;
            string field = sfd.SummarizedField.FormulaName.Substring(1, sfd.SummarizedField.FormulaName.Length - 2);
            string operation = string.Empty;
            switch (sfd.Operation)
            {
                case SummaryOperation.Average:
                    operation = "Avg";
                    break;
                case SummaryOperation.Count:
                    operation = "Count";
                    break;
                case SummaryOperation.Maximum:
                    operation = "Max";
                    break;
                case SummaryOperation.Median:
                    operation = "Median";
                    break;
                case SummaryOperation.Minimum:
                    operation = "Min";
                    break;
                case SummaryOperation.Mode:
                    operation = "Mode";
                    break;
                case SummaryOperation.Sum:
                    operation = "Sum";
                    break;
                case SummaryOperation.DistinctCount:
                    operation = "CountDistinct";
                    break;
                case SummaryOperation.SampleStandardDeviation:
                    operation = "StDev";
                    break;
                case SummaryOperation.PopStandardDeviation:
                    operation = "StDevP";
                    break;
                default:
                    // Variance, NthLargest and the others have no aggregate function in Stimulsoft, and the name of
                    // Crystal in the text broke the compilation of the whole report
                    warningList.Add(StiWarning.GetWarningFormula(obj.Name,
                        $"The summary {sfd.Operation} is not supported"));
                    return string.Empty;
            }
            operation = GetTypedSummaryOperation(operation, sfd.SummarizedField.ValueType);
            if (sfd.Group != null)
            {
                DictionaryEntry dicEntry = new DictionaryEntry();
                dicEntry.Key = component;
                string groupField = sfd.Group.ConditionField.FormulaName.Substring(1, sfd.Group.ConditionField.FormulaName.Length - 2);
                dicEntry.Value = Tuple.Create(groupField, GetGroupPeriod(sfd.Group));
                summaryFieldsList.Add(dicEntry);
                if (operation == "Count")
                    return GetSummaryCountText("{}", field);

                var groupCondition = GetSummaryNotNullCondition(operation, field);
                if (groupCondition != null)
                    return "{" + operation + "If({}," + ReplaceFieldsAndVariables(field) + ", " + groupCondition + ")}";

                return "{" + operation + "({}," + ReplaceFieldsAndVariables(field) + ")}";
            }
            else
            {
                if (operation == "Count")
                    return GetSummaryCountText(string.Empty, field);

                var condition = GetSummaryNotNullCondition(operation, field);
                if (condition != null)
                    return "{" + operation + "If(" + ReplaceFieldsAndVariables(field) + ", " + condition + ")}";

                return "{" + operation + "(" + ReplaceFieldsAndVariables(field) + ")}";
            }
        }

        /// <summary>
        /// Count of a database field skips its NULL values like Crystal. The band of a group is "{}" here, it is put
        /// instead of "{}," after the import of the bands.
        /// </summary>
        private string GetSummaryCountText(string band, string field)
        {
            var condition = GetNotNullCondition(field);
            if (condition == null)
                return band.Length > 0 ? "{Count({},)}" : "{Count()}";

            var separator = band.Length > 0 ? ", " : string.Empty;
            return $"{{CountIf({band}{separator}{condition})}}";
        }

        /// <summary>
        /// Average, Minimum and Maximum of Crystal skip NULL; Stimulsoft takes NULL of a database field as 0, which
        /// lowers the average and may become the minimum. Sum is not changed by the zeros.
        /// </summary>
        private string GetSummaryNotNullCondition(string operation, string field)
        {
            return operation == "Avg" || operation.StartsWith("Min") || operation.StartsWith("Max")
                ? GetNotNullCondition(field)
                : null;
        }

        /// <summary>
        /// Min and Max of Stimulsoft are numeric: a string or a date gave 0, the functions MinStr, MinDate and others
        /// keep the value.
        /// </summary>
        private static string GetTypedSummaryOperation(string operation, FieldValueType type)
        {
            if (operation != "Min" && operation != "Max")
                return operation;

            switch (type)
            {
                case FieldValueType.StringField:
                    return operation + "Str";

                case FieldValueType.DateField:
                case FieldValueType.DateTimeField:
                    return operation + "Date";

                default:
                    return operation;
            }
        }

        private string GetNotNullCondition(string field)
        {
            var reference = resolver.GetReference(field);
            if (reference == null || string.IsNullOrEmpty(reference.DataSourceName))
                return null;

            return "!" + reference.GetIsNullCode();
        }
        #endregion

        #region Import objects
        /// <summary>
        /// The runtime doesn't give the rows, the columns and the summaries of a cross-tab, so an empty cross-tab
        /// keeps its place and shows that the report has content there.
        /// </summary>
        private StiComponent ImportCrossTabObject(ReportObject obj)
        {
            warningList.Add(StiWarning.GetWarningCrossTab(obj.Name));

            var crossTab = new StiCrossTab();
            ConvertProperties(crossTab, obj);
            return crossTab;
        }

        private StiComponent ImportSubreportObject(ReportObject o)
        {
            StiSubReport subReport = new StiSubReport();
            SubreportObject obj = o as SubreportObject;

            int pageIndex = 0;
            for (int index = 0; index < subreportsList.Count; index++)
            {
                if (obj.SubreportName == (string)subreportsList[index])
                {
                    pageIndex = index + 1;
                }
            }
            if (pageIndex != 0)
            {
                subReport.SubReportPage = stimulReport.Pages[pageIndex];
            }

            subReport.Border = ConvertBorder(obj.Border);
            //subReport.Brush = new StiSolidBrush(obj.Border.BackgroundColor);
            subReport.Brush = new StiSolidBrush(GetBackgroundColorFromBorder(obj.Border));

            ConvertProperties(subReport, obj);
            if (pageIndex != 0)
                SetSubreportPageWidth(stimulReport.Pages[pageIndex], subReport.Width, fittedSubreportPages);

            ApplySubreportLinks(subReport, obj);

            return subReport;
        }


		private StiComponent ImportPictureObject(ReportObject o)
		{
			StiImage image = new StiImage();
			PictureObject obj = o as PictureObject;

            ConvertProperties(image, obj);
            ApplyPicture(image, obj);

			//image = null;
			return image;
		}


        private StiComponent ImportTextObject(ReportObject o)
        {
            StiText text = new StiText();
            TextObject obj = o as TextObject;

            text.Border = ConvertBorder(obj.Border);
            //text.Text = ReplaceFieldsAndVariables(obj.Text.Replace("\n", ""));
            var specialFields = new List<string>();
            var source = GetTextWithSpecialFields(obj, specialFields) ?? obj.Text;
            text.Text = ReplaceSpecialFieldMarkers(
                RemoveSQLExpressionFields(ReplaceFieldsAndVariables(source)), specialFields);
            AddEmbeddedFieldsText(text);
            text.Font = ConvertFont(obj.Font);

            ConvertProperties(text, obj);

            text.TextBrush = new StiSolidBrush(obj.Color);
            //text.Brush = new StiSolidBrush(obj.Border.BackgroundColor);
            text.Brush = new StiSolidBrush(GetBackgroundColorFromBorder(obj.Border));
            text.HorAlignment = ConvertTextAligment(obj.ObjectFormat.HorizontalAlignment);

            //text.WordWrap = obj.ObjectFormat.EnableCanGrow;   //??? only in old versions?
            text.CanGrow = obj.ObjectFormat.EnableCanGrow;
            text.WordWrap = text.CanGrow || !IsSingleWord(text.Text.Value);

            text.Angle = GetTextRotationAngle(obj, "RasTextObject");

            return text;
        }

        /// <summary>
        /// Crystal breaks a line only between the words, so the spaces around a single word don't wrap it. " : " in
        /// a frame narrower than its spaces printed nothing with WordWrap: the colon went to the hidden second line.
        /// A text with fields is not a single word, the values of the fields may have spaces.
        /// </summary>
        private static bool IsSingleWord(string value)
        {
            var word = value?.Trim();
            return !string.IsNullOrEmpty(word) && word.IndexOf('{') < 0 && !word.Any(char.IsWhiteSpace);
        }


		private StiComponent ImportFieldObject(ReportObject o)
		{
			FieldObject obj = o as FieldObject;
            CrTextFormatEnum textFormat = CrTextFormatEnum.crTextFormatStandardText;
            StiComponent component = null;

            object objj = GetPropertyFromHiddenObject(obj.FieldFormat, "RasFieldFormat.StringFormat.TextFormat");
            if (objj != null)
            {
                textFormat = (CrTextFormatEnum)objj;
            }

            if (textFormat == CrTextFormatEnum.crTextFormatRTFText)
            {
                StiRichText text = new StiRichText();
                text.Border = ConvertBorder(obj.Border);

                ConvertProperties(text, obj);

                text.Text = TypeField(obj, text);

                component = text;
            }
            else
            {
                StiText text = new StiText();
                text.Border = ConvertBorder(obj.Border);
                text.Font = ConvertFont(obj.Font);

                ConvertProperties(text, obj);

                text.TextBrush = new StiSolidBrush(obj.Color);
                //text.Brush = new StiSolidBrush(obj.Border.BackgroundColor);
                text.Brush = new StiSolidBrush(GetBackgroundColorFromBorder(obj.Border)); 
                text.HorAlignment = ConvertTextAligment(obj.ObjectFormat.HorizontalAlignment);
                text.WordWrap = obj.ObjectFormat.EnableCanGrow;

                text.Angle = GetTextRotationAngle(obj, "RasFieldObject");

                text.Text = TypeField(obj, text);
                ApplyFieldFormat(text, obj);
                ApplyNullValue(text, obj);

                if (obj.DataSource?.Kind == FieldKind.FormulaField)
                    AddFormulaFieldText(text, obj.DataSource.FormulaName.Trim('{', '}'));

                if (obj.DataSource?.Kind == FieldKind.RunningTotalField)
                    AddRunningTotalText(text, obj.DataSource.FormulaName.Trim('{', '}'));

                component = text;
            }

			return component;
		}


		private StiComponent ImportLineObject(ReportObject o)
		{
            if (usePrimitives)
            {
                LineObject obj = o as LineObject;

                //float lineSize = obj.LineThickness / 20f;
                float lineSize = obj.LineThickness * unit;

                StiLinePrimitive line = null;
                if (obj.Width <= 0)
                {
                    line = new StiVerticalLinePrimitive();
                    line.Height = obj.Height * unit;
                    line.Left += lineSize / 2;
                }
                else
                {
                    line = new StiHorizontalLinePrimitive();
                    line.Width = obj.Width * unit;
                    line.Top += lineSize / 2;
                }
                line.Size = lineSize;
                line.Style = ConvertLineStyle(obj.LineStyle);
                line.Color = obj.LineColor;
                line.Left += obj.Left * unit;
                line.Top += obj.Top * unit;

                return line;
            }
            else
            {
                StiShape shape = new StiShape();
                LineObject obj = o as LineObject;

                shape.Height = obj.Height * unit;
                shape.Width = obj.Width * unit;
                shape.Left = obj.Left * unit;
                shape.Top = obj.Top * unit;

                if (obj.Width <= 0)
                {
                    shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiVerticalLineShapeType();
                    shape.Width = obj.LineThickness * unit;
                }
                else
                {
                    shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiHorizontalLineShapeType();
                    shape.Height = obj.LineThickness * unit;
                }

                shape.Style = ConvertLineStyle(obj.LineStyle);
                shape.BorderColor = obj.LineColor;
                shape.Size = obj.LineThickness * unit;

                return shape;
            }
		}
 

		private StiComponent ImportBoxObject(ReportObject o)
		{
            BoxObject obj = o as BoxObject;

            #region Get round value
            int valueCornerEllipseHeight = 0;
            int valueCornerEllipseWidth = 0;

            object obj1 = GetPropertyFromHiddenComObject(obj, "RasBoxObject.CornerEllipseHeight");
            if (obj1 != null)
            {
                valueCornerEllipseHeight = (int)obj1;
            }
            object obj2 = GetPropertyFromHiddenComObject(obj, "RasBoxObject.CornerEllipseWidth");
            if (obj2 != null)
            {
                valueCornerEllipseWidth = (int)obj2;
            }

            float roundValue = ((valueCornerEllipseWidth + valueCornerEllipseHeight) / 2f) * unit / (float)(obj.Width > obj.Height ? obj.Height : obj.Width);
            roundValue = Math.Min(roundValue, 0.49f);
            #endregion

            if (usePrimitives)
            {
                StiRectanglePrimitive rect = new StiRectanglePrimitive();
                if (roundValue > 0.001)
                {
                    rect = new StiRoundedRectanglePrimitive();
                    (rect as StiRoundedRectanglePrimitive).Round = roundValue;
                }
                rect.Left = obj.Left * unit;
                rect.Top = obj.Top * unit;
                rect.Width = obj.Width * unit;
                rect.Height = obj.Height * unit;
                rect.Size = obj.LineThickness / 20f;
                rect.Style = ConvertLineStyle(obj.LineStyle);
                rect.Color = obj.LineColor;

                return rect;
            }
            else
            {
                StiShape shape = new StiShape();

                shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiRectangleShapeType();
                if (roundValue > 0.001)
                {
                    shape.ShapeType = new Stimulsoft.Report.Components.ShapeTypes.StiRoundedRectangleShapeType();
                    (shape.ShapeType as Stimulsoft.Report.Components.ShapeTypes.StiRoundedRectangleShapeType).Round = roundValue;
                }

                shape.Height = obj.Height * unit;
                shape.Width = obj.Width * unit;
                shape.Left = obj.Left * unit;
                shape.Top = obj.Top * unit;

                shape.BorderColor = obj.Border.BorderColor;
                shape.Style = ConvertLineStyle(obj.LineStyle);
                shape.Size = obj.LineThickness * unit;

                return shape;
            }
        }
        #endregion

        #region Converters
        /// <summary>
        /// Crystal names some fonts with the style, like "Verdana,Bold". The comma of the name splits the saved font
        /// of Stimulsoft, the style was read as the size, and the report didn't load at all (G3192, G3194, G3195).
        /// The style is kept by the style of the font. The report saves the original name, which GDI+ keeps as it was
        /// asked, while the name of the font is already resolved to Verdana.
        /// </summary>
        private static Font ConvertFont(Font font)
        {
            var name = font?.OriginalFontName ?? font?.Name;
            var comma = name?.IndexOf(',') ?? -1;
            if (comma <= 0)
                return font;

            return new Font(name.Substring(0, comma).Trim(), font.Size, font.Style, font.Unit, font.GdiCharSet);
        }

        private static Type ConvertType(FieldValueType valueType)
        {
            switch (valueType)
            {
                case FieldValueType.BooleanField:
                    return typeof(bool);

                case FieldValueType.CurrencyField:
                    return typeof(decimal);

                case FieldValueType.DateField:
                case FieldValueType.DateTimeField:
                    return typeof(DateTime);

                case FieldValueType.Int16sField:
                case FieldValueType.Int16uField:
                case FieldValueType.Int32sField:
                case FieldValueType.Int32uField:
                case FieldValueType.Int8sField:
                case FieldValueType.Int8uField:
                    return typeof(int);

                case FieldValueType.NumberField:
                    return typeof(double);

                case FieldValueType.StringField:
                case FieldValueType.PersistentMemoField:
                case FieldValueType.TransientMemoField:
                    return typeof(string);

                case FieldValueType.BitmapField:
                case FieldValueType.IconField:
                case FieldValueType.PictureField:
                    return typeof(string);

                case FieldValueType.TimeField:
                    return typeof(TimeSpan);

                default:
                    return typeof(object);
            }
        }
        
        
        private static StiTextHorAlignment ConvertTextAligment(Alignment alignment)
        {
            switch (alignment)
            {
                case Alignment.LeftAlign:
                    return StiTextHorAlignment.Left;

                case Alignment.RightAlign:
                    return StiTextHorAlignment.Right;

                case Alignment.HorizontalCenterAlign:
                    return StiTextHorAlignment.Center;

                default:
                    return (StiTextHorAlignment)0;
            }
        }


        private static StiPenStyle ConvertLineStyle(LineStyle lineStyle)
		{
			switch (lineStyle)
			{
				case LineStyle.SingleLine:
				{
					return StiPenStyle.Solid;
				}
				case LineStyle.DotLine:
				{
					return StiPenStyle.Dot;
				}
				case LineStyle.DashLine:
				{
					return StiPenStyle.Dash;
				}
				default:
				{
					return StiPenStyle.None;
				}
			}
		}
		
		
		private static StiBorder ConvertBorder(Border border)
		{
			StiBorderSides sides = StiBorderSides.None;

			bool solid = false;

			#region Get sides
			if (ConvertLineStyle(border.TopLineStyle) != StiPenStyle.None)
			{
				sides |= StiBorderSides.Top;
				if (ConvertLineStyle(border.TopLineStyle) == StiPenStyle.Solid)
				{
					solid = true;
				}
			}
			if (ConvertLineStyle(border.RightLineStyle) != StiPenStyle.None)
			{
				sides |= StiBorderSides.Right;
				if (ConvertLineStyle(border.RightLineStyle) == StiPenStyle.Solid)
				{
					solid = true;
				}
			}
			if (ConvertLineStyle(border.BottomLineStyle) != StiPenStyle.None)
			{
				sides |= StiBorderSides.Bottom;
				if (ConvertLineStyle(border.BottomLineStyle) == StiPenStyle.Solid)
				{
					solid = true;
				}
			}
			if (ConvertLineStyle(border.LeftLineStyle) != StiPenStyle.None)
			{
				sides |= StiBorderSides.Left;
				if (ConvertLineStyle(border.LeftLineStyle) == StiPenStyle.Solid)
				{
					solid = true;
				}
			}
			#endregion

			StiBorder brd = new StiBorder();
            brd.Side = sides;

			if (solid)
			{
				brd.Style = StiPenStyle.Solid;
			}
			brd.Color = border.BorderColor;

			return brd;
		}


		private static void ConvertProperties(StiComponent comp, ReportObject obj)
		{
			comp.Height = obj.Height * unit;
			comp.Width = obj.Width * unit;
			comp.Left = obj.Left * unit;
			comp.Top = obj.Top * unit;

			comp.CanGrow = obj.ObjectFormat.EnableCanGrow;
			comp.Enabled = !(obj.ObjectFormat.EnableSuppress);
        }
        #endregion

	}
}
