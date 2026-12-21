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
using System.Text;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using CrystalDecisions.CrystalReports.Engine;
using Import.CrystalReports.Formulas;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using Ras = CrystalDecisions.ReportAppServer.ReportDefModel;

namespace Import.CrystalReports
{
    /// <summary>
    /// The report objects which the engine of Crystal describes only partly: the pictures, the blob fields and
    /// the special fields inside the text objects. Their content is read through the object model of the RAS.
    /// </summary>
    public sealed partial class StiCrystalReportsHelper
    {
        #region Consts.Objects
        private const char SpecialFieldMarker = '\0';

        // Crystal text may contain control characters that are invalid even as references in XML 1.0.
        private static readonly Regex InvalidTextCharacter = new Regex(@"[\x00-\x08\x0B\x0C\x0E-\x1F]");
        #endregion

        #region Fields.Objects
        private ReportDocument mainDocument;
        private StiCrystalPictureReader pictureReader;
        private string pictureSubreport;
        #endregion

        #region Properties.Objects
        internal int RasImageCount { get; private set; }

        internal int FallbackImageCount { get; private set; }
        #endregion

        #region Methods.Objects
        /// <summary>
        /// PictureData contains a packed DIB. StiImage needs the BMP file header as well.
        /// The palette and bit masks precede the pixels and are part of the DIB.
        /// </summary>
        private static byte[] GetPictureBytes(Ras.ISCRPictureObject picture)
        {
            byte[] data;
            try
            {
                data = picture?.PictureData?.ByteArray;
            }
            catch (COMException)
            {
                return null;
            }

            if (data == null || data.Length < 14)
                return null;

            if (data[0] == 'B' && data[1] == 'M')
                return data;

            if (data.Length < 40)
                return null;

            var size = BitConverter.ToInt32(data, 0);
            if (size != 40 && size != 52 && size != 56 && size != 108 && size != 124)
                return null;

            var depth = BitConverter.ToUInt16(data, 14);
            var compression = BitConverter.ToUInt32(data, 16);
            var colors = BitConverter.ToUInt32(data, 32);
            if (colors == 0 && (depth == 1 || depth == 4 || depth == 8))
                colors = 1u << depth;

            var offset = size + colors * 4L;
            if (size == 40 && (compression == 3 || compression == 6))
                offset += compression == 3 ? 12 : 16;

            if (offset >= data.Length)
                return null;

            var bytes = new byte[checked(14 + data.Length)];
            bytes[0] = (byte)'B';
            bytes[1] = (byte)'M';
            BitConverter.GetBytes(bytes.Length).CopyTo(bytes, 2);
            BitConverter.GetBytes(14 + (int)offset).CopyTo(bytes, 10);
            Buffer.BlockCopy(data, 0, bytes, 14, data.Length);
            return bytes;
        }

        /// <summary>
        /// A picture keeps its image in the report; Crystal stretches it to the frame of the object. The formula
        /// of the graphic location becomes the URL of the image.
        /// </summary>
        private void ApplyPicture(StiImage image, ReportObject obj)
        {
            image.Stretch = true;

            var picture = GetRasReportObject(obj) as Ras.ISCRPictureObject;
            var bytes = GetPictureBytes(picture);
            if (bytes != null)
            {
                RasImageCount++;
            }
            else
            {
                if (pictureReader == null)
                    pictureReader = new StiCrystalPictureReader();

                bytes = pictureReader.Get(mainDocument.FileName, pictureSubreport, obj.Name);

                if (bytes?.Length > 0)
                    FallbackImageCount++;
            }

            if (bytes != null && bytes.Length > 0)
                image.ImageBytes = bytes;

            var location = picture?.GraphicLocationFormula?.Text;
            if (!string.IsNullOrWhiteSpace(location))
            {
                pendingTranslations.Add(() =>
                {
                    var expression = TranslateFormula(location, image.Name + ".GraphicLocation");
                    if (expression != null && expression.Type == typeof(string))
                        image.ImageURL.Value = "{" + expression.Code + "}";
                });
            }

            if (image.ImageBytes == null && string.IsNullOrWhiteSpace(location))
                warningList.Add(StiWarning.GetWarningPicture(obj.Name));
        }

        /// <summary>
        /// Crystal fills the linked parameters of a subreport from the fields of the main report for every print:
        /// {?Pm-Orders.Customer} gets {Orders.Customer}. The links were not imported, so the parameters stayed empty
        /// and the filters of the subreport took no rows: the header of an invoice printed empty fields. A link
        /// becomes a parameter of the subreport, which sets the variable of the parameter before the print.
        /// </summary>
        private void ApplySubreportLinks(StiSubReport subReport, ReportObject obj)
        {
            var links = (GetRasReportObject(obj) as Ras.ISCRSubreportObject)?.SubreportLinks;
            if (links == null)
                return;

            foreach (Ras.ISCRSubreportLink link in links)
            {
                var parameterName = link.LinkedParameterName?.Trim('{', '}', '?');
                var field = link.MainReportFieldName;
                if (string.IsNullOrEmpty(parameterName) || string.IsNullOrEmpty(field))
                    continue;

                var variable = stimulReport.Dictionary.Variables[GetParameterVariableName(parameterName)];
                if (variable == null)
                    continue;

                if (LinkParameterToParameter(variable, field))
                    continue;

                pendingTranslations.Add(() =>
                {
                    var expression = TranslateFormula(field, subReport.Name + "." + parameterName,
                        allowSummaries: false);
                    var code = GetParameterCode(expression, variable.Type);
                    if (code == null)
                    {
                        if (expression != null)
                            warningList.Add(StiWarning.GetWarningFormula(subReport.Name + "." + parameterName,
                                $"The link from {field} can't set a parameter of the type {variable.Type.Name}"));

                        return;
                    }

                    subReport.Parameters.Add(new StiParameter
                    {
                        Name = variable.Name,
                        Expression = code
                    });
                });
            }
        }

        /// <summary>
        /// A link from a parameter of the main report, {?User} to {?ID} of the subreport. A parameter of the
        /// subreport object sets the variable when the subreport prints, but the SQL of the subreport is run
        /// earlier, with the empty variable, and a link between two multi-value parameters was not set at all:
        /// the type of a list has no code of a cast. The parameter of the subreport gets no variable of its own,
        /// the subreport reads the variable of the main report: it has the value from the start and for any type.
        /// An expression variable would not do, the compilation drops the expression of a list.
        /// </summary>
        private bool LinkParameterToParameter(StiVariable variable, string field)
        {
            if (!field.StartsWith("{?") || !field.EndsWith("}"))
                return false;

            var sourceName = htVariableConversion[field.Substring(1, field.Length - 2)] as string;
            if (sourceName == null)
                return false;

            // The parameters of one name share one variable, the link is already there
            if (sourceName == variable.Name)
                return true;

            var source = stimulReport.Dictionary.Variables[sourceName];
            if (source == null || source.Type != variable.Type || !linkedParameters.Contains(variable.Name))
                return false;

            linkedParameterSources[variable.Name] = sourceName;
            stimulReport.Dictionary.Variables.Remove(variable);
            return true;
        }

        /// <summary>
        /// The page of a subreport is imported after the main report and creates the variables of its parameters
        /// again. A parameter linked to a parameter of the main report gives the name of that variable instead
        /// and its own variable is removed.
        /// </summary>
        private string GetLinkedParameterSource(StiVariable variable)
        {
            string sourceName;
            if (!linkedParameterSources.TryGetValue(variable.Name, out sourceName))
                return null;

            stimulReport.Dictionary.Variables.Remove(variable);
            return sourceName;
        }

        /// <summary>
        /// The variables of the parameters of the subreports which get their values by the links. Crystal doesn't
        /// ask the user for them, but every parameter was requested from the user: the dialog showed the dates
        /// twice. A parameter of the main report with the same name shares the variable and stays requested.
        /// </summary>
        private void CollectLinkedParameters(ReportDocument crystalReport)
        {
            linkedParameters.Clear();
            linkedParameterSources.Clear();

            var ownNames = new HashSet<string>();
            foreach (ParameterFieldDefinition parameter in crystalReport.DataDefinition.ParameterFields)
            {
                var name = GetParameterVariableName(parameter.ParameterFieldName);
                if (string.IsNullOrEmpty(parameter.ReportName))
                    ownNames.Add(name);

                else if (IsLinkedParameter(parameter))
                    linkedParameters.Add(name);
            }

            linkedParameters.ExceptWith(ownNames);
        }

        private static bool IsLinkedParameter(ParameterFieldDefinition parameter)
        {
            try
            {
                return parameter.IsLinked();
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// The code which sets a variable of a parameter: a number parameter is double, a field may be decimal.
        /// </summary>
        private static string GetParameterCode(StiCrystalExpression expression, Type type)
        {
            if (expression == null)
                return null;

            if (expression.Type == type)
                return expression.Code;

            var isNumber = expression.Type == typeof(int) || expression.Type == typeof(decimal) ||
                expression.Type == typeof(double) || expression.Type == typeof(long);

            if (!isNumber)
                return null;

            if (type == typeof(decimal))
                return $"(decimal){expression.ToOperand()}";

            return type == typeof(double) ? $"(double){expression.ToOperand()}" : null;
        }

        /// <summary>
        /// A blob field shows the image of a column of the database.
        /// </summary>
        private StiComponent ImportBlobFieldObject(ReportObject obj)
        {
            var image = new StiImage();
            ConvertProperties(image, obj);
            image.Stretch = true;

            var blob = GetRasReportObject(obj) as Ras.ISCRBlobFieldObject;
            var field = blob?.DataSourceName;
            if (field != null && field.StartsWith("{") && field.EndsWith("}"))
            {
                var column = htFieldNameConversion[field.Substring(1, field.Length - 2)] as string;
                if (column != null)
                    image.DataColumn = column;
            }

            return image;
        }

        /// <summary>
        /// The engine of Crystal shows a special field inside a text object by its bare name: "PrintDate PrintTime"
        /// was printed as it is. The paragraphs of RAS tell the special fields from the text, so the text is built
        /// from them again, with a marker for every special field; the markers are replaced by the expressions after
        /// the fields of the text are converted. A plain text with braces gets a marker too, its braces are not
        /// fields. Null when the text has neither, or when the paragraphs don't give the text of the engine.
        /// </summary>
        private string GetTextWithSpecialFields(TextObject obj, List<string> expressions)
        {
            var rasText = GetRasReportObject(obj) as Ras.ISCRTextObject;
            var paragraphs = rasText?.Paragraphs;
            if (paragraphs == null || paragraphs.Count == 0)
                return null;

            var engineText = new StringBuilder();
            var result = new StringBuilder();
            for (var index = 0; index < paragraphs.Count; index++)
            {
                if (index > 0)
                {
                    engineText.Append('\n');
                    result.Append('\n');
                }

                foreach (Ras.ISCRParagraphElement element in paragraphs[index].ParagraphElements)
                {
                    var field = element as Ras.ISCRParagraphFieldElement;
                    var value = field != null ? field.DataSource : (element as Ras.ISCRParagraphTextElement)?.Text;
                    engineText.Append(value);

                    var expression = field != null && !string.IsNullOrEmpty(value) && !value.StartsWith("{")
                        ? GetSpecialFieldText(value, field.FieldFormat)
                        : null;

                    // The braces of a plain text are its characters, not a field: the lessons of the corpus explain
                    // their formulas as "look at the {@period} formula" (G2914, G2938, G2946, G2947)
                    if (field == null && value != null && value.IndexOfAny(new[] { '{', '}' }) >= 0)
                        expression = EscapeBraces(value);

                    if (expression == null)
                    {
                        result.Append(value);
                        continue;
                    }

                    result.Append(SpecialFieldMarker).Append(expressions.Count).Append(SpecialFieldMarker);
                    expressions.Add(expression);
                }
            }

            if (expressions.Count == 0 || engineText.ToString() != obj.Text?.Replace("\r", string.Empty))
            {
                expressions.Clear();
                return null;
            }

            return obj.Text.Contains("\r\n") ? result.ToString().Replace("\n", "\r\n") : result.ToString();
        }

        /// <summary>
        /// The text with its braces printed by the expressions {"{"} and {"}"}, both modes print them so.
        /// </summary>
        private static string EscapeBraces(string text)
        {
            var result = new StringBuilder();
            foreach (var ch in text)
            {
                if (ch == '{' || ch == '}')
                    result.Append("{\"").Append(ch).Append("\"}");

                else
                    result.Append(ch);
            }

            return result.ToString();
        }

        private static string ReplaceSpecialFieldMarkers(string text, List<string> expressions)
        {
            for (var index = 0; index < expressions.Count; index++)
            {
                text = text.Replace($"{SpecialFieldMarker}{index}{SpecialFieldMarker}", expressions[index]);
            }

            if (string.IsNullOrEmpty(text))
                return text;

            return InvalidTextCharacter.Replace(text, match => match.Index == text.Length - 1 ? "" : " ");
        }

        /// <summary>
        /// The text of a special field by the format of its paragraph element; null for an unknown special field.
        /// </summary>
        private static string GetSpecialFieldText(string name, Ras.FieldFormat format)
        {
            var isDefault = format?.CommonFormat == null || format.CommonFormat.EnableSystemDefault;
            var date = GetSpecialDate(name);
            if (date != null)
                return GetDateText(date, GetDatePattern(format?.DateFormat, isDefault));

            var time = GetSpecialTime(name);
            if (time != null)
                return GetDateText(time, GetTimePattern(format?.TimeFormat, isDefault));

            var text = GetSpecialVarField(name, numericSecond: false);
            return string.IsNullOrEmpty(text) ? null : text;
        }
        #endregion
    }
}
