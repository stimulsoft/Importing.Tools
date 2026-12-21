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
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using Import.CrystalReports.Formulas;
using Stimulsoft.Base.Drawing;
using Stimulsoft.Report;
using Stimulsoft.Report.Components;
using Stimulsoft.Report.Dictionary;
using Ras = CrystalDecisions.ReportAppServer.ReportDefModel;
using RasData = CrystalDecisions.ReportAppServer.DataDefModel;

namespace Import.CrystalReports
{
    /// <summary>
    /// The translation of the formulas of Crystal to the expressions of Stimulsoft. The formulas are collected while
    /// the page is converted and are translated at the end, when the bands of the groups are known.
    /// </summary>
    public sealed partial class StiCrystalReportsHelper
    {
        #region Consts.Formulas
        private const string FormatColor = "Color";
        private const string FormatBackColor = "BackColor";
        private const string FormatStyle = "Style";
        private const string FormatName = "FontName";
        private const string FormatSize = "FontSize";
        private const string FormatUnderline = "Underline";
        private const string FormatStrikeout = "Strikeout";
        private const int MaxResultFormulaDepth = 10;
        #endregion

        #region Consts.Summaries
        private static readonly Regex SummaryWithoutArguments = new Regex(
            @"(?<![\w.])(Sum|Count|Avg|Min|Max|Median|Mode|CountDistinct|StDev|StDevP)\w*\(\s*\)",
            RegexOptions.Compiled);
        #endregion

        #region Fields.Formulas
        private StiCrystalReportResolver resolver;
        private Dictionary<string, StiCrystalFormulaField> formulaFields;
        private List<Action> pendingTranslations;
        private Dictionary<StiText, string> formulaTexts;
        private List<StiBand> suppressedBands;
        private Dictionary<string, string> specifiedGroupNames;
        private Dictionary<string, StiCrystalReference> globalVariables;
        private StiPage formulaPage;
        private List<StiCrystalCustomFunction> customFunctions;
        private readonly Dictionary<string, RasData.ISCRFormulaField> rasFormulaFields =
            new Dictionary<string, RasData.ISCRFormulaField>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> areaSuppression =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> sectionSuppression =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        #endregion

        #region Methods.Formulas
        /// <summary>
        /// Starts the formulas of a page: the main report and every subreport have their own fields and formulas.
        /// </summary>
        private void InitFormulas(StiPage page)
        {
            if (page == stimulReport.Pages[0])
                customFunctions = null;

            formulaPage = page;
            runningTotals = null;
            runningTotalTranslations = null;
            runningTotalVariables = null;
            resolver = new StiCrystalReportResolver();
            resolver.ReferenceResolving += Resolver_ReferenceResolving;
            resolver.VariableResolving = GetGlobalVariable;
            formulaFields = new Dictionary<string, StiCrystalFormulaField>(StringComparer.OrdinalIgnoreCase);
            pendingTranslations = new List<Action>();
            formulaTexts = new Dictionary<StiText, string>();
            suppressedBands = new List<StiBand>();
            specifiedGroupNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The main report and all its subreports share the custom functions.
        /// </summary>
        private void AddCustomFunctions()
        {
            if (customFunctions == null)
                customFunctions = ReadCustomFunctions();

            foreach (var function in customFunctions)
            {
                resolver.AddFunction(function);
            }
        }

        private List<StiCrystalCustomFunction> ReadCustomFunctions()
        {
            var functions = new List<StiCrystalCustomFunction>();
            RasData.CustomFunctions rasFunctions;
            try
            {
                rasFunctions = rasClient?.CustomFunctionController.GetCustomFunctions();
            }
            catch (Exception e)
            {
                warningList.Add(StiWarning.GetWarningFormula("Custom functions", e.Message));
                return functions;
            }

            if (rasFunctions == null)
                return functions;

            for (var index = 0; index < rasFunctions.Count; index++)
            {
                var function = rasFunctions[index];
                try
                {
                    var basic = function.Syntax == RasData.CrFormulaSyntaxEnum.crFormulaSyntaxBasic;
                    functions.Add(basic
                        ? StiCrystalParser.ParseBasicFunction(function.Name, function.Text)
                        : StiCrystalParser.ParseFunction(function.Name, function.Text));
                }
                catch (StiCrystalFormulaException e)
                {
                    warningList.Add(StiWarning.GetWarningFormula(function.Name, e.Message));
                }
            }

            return functions;
        }

        /// <summary>
        /// Adds a formula field. Until the formula is translated its variable is a string with the text of the formula:
        /// the variable checks its value, so the declared type is set together with the translated expression.
        /// </summary>
        private void AddFormulaField(string name, string text, StiVariable variable, Type declaredType,
            bool nullsAsDefault, bool isBasic)
        {
            formulaFields[name] = new StiCrystalFormulaField(name, text, variable, declaredType)
            {
                NullsAsDefault = nullsAsDefault,
                IsBasic = isBasic
            };
            resolver.AddReference(name, new StiCrystalReference(variable.Name, declaredType));
        }

        /// <summary>
        /// Engine exposes the same field and section names as RAS. Index one document at a time because a
        /// subreport can reuse the names of the main report with different formulas and section options.
        /// </summary>
        private void SetFormulaMetadata(RasData.ISCRDataDefinition definition)
        {
            rasFormulaFields.Clear();
            areaSuppression.Clear();
            sectionSuppression.Clear();

            try
            {
                var fields = definition?.FormulaFields;

                if (fields != null)
                {
                    for (var index = 0; index < fields.Count; index++)
                    {
                        if (fields[index] is RasData.ISCRFormulaField field && !string.IsNullOrEmpty(field.Name))
                            rasFormulaFields[field.Name] = field;
                    }
                }
            }
            catch (Exception e)
            {
                warningList.Add(StiWarning.GetWarningFormula("Formula fields", e.Message));
            }

            try
            {
                var areas = rasReportDefinition?.Areas;
                if (areas == null)
                    return;

                for (var index = 0; index < areas.Count; index++)
                {
                    var area = areas[index];
                    var areaFormula = GetSuppressFormula(area.Format?.ConditionFormulas);
                    var sections = area.Sections;

                    for (var part = 0; part < sections.Count; part++)
                    {
                        var section = sections[part];
                        var name = section.Name;

                        if (!string.IsNullOrEmpty(name))
                        {
                            areaSuppression[name] = areaFormula;
                            sectionSuppression[name] = GetSuppressFormula(section.Format?.ConditionFormulas);
                        }
                    }
                }
            }
            catch (Exception e)
            {
                warningList.Add(StiWarning.GetWarningFormula("Section suppression", e.Message));
            }
        }

        /// <summary>
        /// True for a formula in Basic syntax: Formula = ..., If ... End If, Dim. The text of such a formula was
        /// parsed as Crystal syntax and failed: 373 formulas in 37 reports of the corpus, G0318 among them.
        /// </summary>
        private bool IsBasicFormula(FormulaFieldDefinition formula)
        {
            try
            {
                rasFormulaFields.TryGetValue(formula.Name, out var rasFormula);
                return rasFormula?.Syntax == RasData.CrFormulaSyntaxEnum.crFormulaSyntaxBasic;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>
        /// The option of the formula "Default Values for Nulls" or the option of the report which converts NULL
        /// of the fields to the default values.
        /// </summary>
        private bool GetNullsAsDefault(ReportDocument report, FormulaFieldDefinition formula)
        {
            if (ConvertsNullsToDefault(report))
                return true;

            try
            {
                rasFormulaFields.TryGetValue(formula.Name, out var rasFormula);
                return rasFormula?.FormulaNullTreatment == RasData.CrFormulaNullTreatmentEnum.crTreatNullAsDefaultValue;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>
        /// The option of the report which converts NULL of the fields to the default values. Some reports don't give
        /// their options, then the report keeps the default of Crystal.
        /// </summary>
        private static bool ConvertsNullsToDefault(ReportDocument report)
        {
            if (report == null || StiCrystalVersion.Loaded.Major < StiCrystalVersion.CrystalForVS)
                return false;

            try
            {
                return ReadNullOption(report);
            }
            catch (Exception)
            {
                return false;
            }
        }

        // XI R2 and 2008 do not expose this option. Resolve the 13.x getter only when needed.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private static bool ReadNullOption(ReportDocument report) => report.ReportOptions.ConvertNullFieldToDefault;

        /// <summary>
        /// Translates all the collected formulas: first the formula fields, then the conditions and the filters.
        /// </summary>
        private void ApplyPendingTranslations()
        {
            TranslateRunningTotals();

            foreach (var formula in formulaFields.Values)
            {
                TranslateFormulaField(formula);
            }

            foreach (var action in pendingTranslations)
            {
                try
                {
                    action();
                }
                catch (Exception ex) when (CanContinue(ex))
                {
                    RecordFailure(formulaPage.Name + " (expression)", ex);
                }
            }

            pendingTranslations.Clear();
            KeepAssignmentsCalculated();
            CompleteCharts();
        }

        /// <summary>
        /// Crystal calculates the formulas which assign global variables even when their objects or sections are
        /// suppressed. The interpretation mode skips a disabled component, so such a text stays enabled with zero
        /// height, and its suppressed section becomes a band of zero height where the other objects are disabled.
        /// </summary>
        private void KeepAssignmentsCalculated()
        {
            var texts = formulaTexts
                .Where(p => formulaFields.TryGetValue(p.Value, out var formula) && formula.HasAssignments)
                .Select(p => p.Key)
                .ToList();

            foreach (var band in suppressedBands)
            {
                if (!band.Components.OfType<StiText>().Any(texts.Contains))
                    continue;

                band.Enabled = true;
                band.Height = 0;
                band.CanGrow = false;
                band.Brush = new StiEmptyBrush();

                foreach (StiComponent component in band.Components)
                {
                    if (!texts.Contains(component as StiText))
                        component.Enabled = false;
                }
            }

            foreach (var text in texts)
            {
                if (text.Enabled && !suppressedBands.Contains(text.Parent as StiBand))
                    continue;

                text.Enabled = true;
                text.Height = 0;
                text.CanGrow = false;
                text.CanShrink = false;
                text.Border = new StiBorder();
                text.Brush = new StiEmptyBrush();

                if (suppressedBands.Contains(text.Parent as StiBand))
                    text.Top = 0;
            }
        }

        /// <summary>
        /// Translates a formula field to the expression of its variable. A formula which can't be translated keeps
        /// its text as the value of the variable, and its reference is removed, so the formulas which use it are not
        /// translated either: an expression with a wrong reference would break the compilation of the report.
        /// </summary>
        private void TranslateFormulaField(StiCrystalFormulaField formula)
        {
            if (formula.IsTranslated || formula.IsTranslating)
                return;

            formula.IsTranslating = true;
            var variable = formula.Variable;
            var reference = resolver.GetReference(formula.Name);
            try
            {
                var translator = new StiCrystalTranslator(resolver) { IsBasic = formula.IsBasic };
                var declaredType = formula.DeclaredType == typeof(object) ? null : formula.DeclaredType;
                var expression = translator.Translate(formula.Text, declaredType);

                // An empty formula or one of comments only prints nothing in Crystal, its type is the string
                if (expression == null && (declaredType == null || declaredType == typeof(string)))
                    expression = new StiCrystalExpression("\"\"", typeof(string), isAtomic: true);

                if (expression == null)
                    throw new StiCrystalFormulaException("The formula is empty");

                reference.Type = expression.Type;
                reference.IsCurrency = expression.IsCurrency;

                // A running function and a summary are calculated only in a text, which gets the expression inline,
                // so the variable keeps the text of the formula: the code of a variable doesn't know Count()
                if (IsRunningExpression(expression.Code) || translator.HasSummaries)
                {
                    variable.InitBy = StiVariableInitBy.Value;
                    variable.Type = typeof(string);
                    variable.Value = formula.Text.Replace("\r", "").Replace("\n", " ");
                }

                else
                {
                    variable.InitBy = StiVariableInitBy.Expression;
                    variable.Value = expression.Code;
                    variable.Type = expression.Type;
                }

                formula.HasAssignments = translator.HasAssignments;

                if (translator.HasSummaries)
                {
                    formula.InlineExpression = expression.Code;
                    reference.Expression = "(" + expression.Code + ")";
                    reference.HasSummaries = true;
                }

                if (!formula.NullsAsDefault)
                    reference.NullFields = StiCrystalNullFields.Collect(
                        StiCrystalParser.Parse(formula.Text, formula.IsBasic), resolver);

                if (!formula.IsUnused)
                    WarnAboutDrillDown(translator);
            }
            catch (Exception e) when (CanContinue(e))
            {
                resolver.RemoveReference(formula.Name);
                variable.InitBy = StiVariableInitBy.Value;
                variable.Type = typeof(string);
                variable.Value = formula.Text.Replace("\r", "").Replace("\n", " ");

                // A formula which the report doesn't use is often left from a removed table or field: two thirds of
                // the unknown references of the corpus were such formulas, their warnings hid the real ones
                if (!(e is StiCrystalFormulaException error))
                    RecordFailure(formula.Name, e);
                else if (!formula.IsUnused)
                    warningList.Add(StiWarning.GetWarningFormula(formula.Name, GetWarningMessage(error)));
            }
            finally
            {
                formula.IsTranslating = false;
                formula.IsTranslated = true;
            }
        }

        /// <summary>
        /// Puts the text of a formula field instead of a reference to it at the ends of the branches. The color of
        /// a formula of the formatting is often a formula of the report, {@ColorContentText} after the template of
        /// Crystal in 45 formulas of the corpus, and its constants are in the text of that formula. The tree is the
        /// copy which the inliner of the functions made, it is changed in place.
        /// </summary>
        private StiCrystalNode InlineResultFormulas(StiCrystalNode node, int depth)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.Reference:
                    StiCrystalFormulaField formula;
                    if (depth >= MaxResultFormulaDepth || !formulaFields.TryGetValue(node.Text, out formula))
                        return node;

                    try
                    {
                        var body = StiCrystalParser.Parse(formula.Text, formula.IsBasic);
                        return InlineResultFormulas(StiCrystalFunctionInliner.Inline(body, resolver), depth + 1);
                    }
                    catch (StiCrystalFormulaException)
                    {
                        return node;
                    }

                case StiCrystalNodeKind.If:
                    for (var index = 1; index < node.Children.Count; index++)
                    {
                        node.Children[index] = InlineResultFormulas(node.Children[index], depth);
                    }

                    return node;

                case StiCrystalNodeKind.Select:
                    foreach (var branch in node.Children.Skip(1))
                    {
                        var last = branch.Children.Count - 1;
                        branch.Children[last] = InlineResultFormulas(branch.Children[last], depth);
                    }

                    return node;

                case StiCrystalNodeKind.Sequence:
                    if (node.Children.Count > 0)
                        node.Children[node.Children.Count - 1] =
                            InlineResultFormulas(node.Children[node.Children.Count - 1], depth);

                    return node;
            }

            return node;
        }

        /// <summary>
        /// The message of the warning about a formula. A reference to a formula which the import couldn't translate
        /// is not unknown: the message names that formula, whose own warning tells the cause.
        /// </summary>
        private string GetWarningMessage(StiCrystalFormulaException e)
        {
            StiCrystalFormulaField formula;
            if (e.Reference != null && formulaFields.TryGetValue(e.Reference, out formula) && formula.IsTranslated)
                return $"Uses the formula {{{e.Reference}}}, which is not translated";

            return e.Message;
        }

        /// <summary>
        /// Translates a formula which is not a formula field: a condition or a filter. Returns null and adds a warning
        /// if the formula can't be translated; returns null without a warning for an empty formula. Without
        /// allowSummaries a summary fails too: the parameters of a subreport are plain code, which has no aggregate
        /// functions (G2032: MaxDate in a link of a subreport broke the compilation).
        /// </summary>
        private StiCrystalExpression TranslateFormula(string text, string place,
            StiCrystalReference currentFieldValue = null, bool allowSummaries = true, bool? defaultSuppress = null)
        {
            if (string.IsNullOrWhiteSpace(text))
                return null;

            resolver.CurrentFieldValue = GetInlineFieldValue(currentFieldValue);
            try
            {
                var translator = new StiCrystalTranslator(resolver) { DefaultSuppress = defaultSuppress };
                var expression = translator.Translate(text);

                if (expression != null)
                    CheckOutsideText(translator, expression);

                if (expression != null && !allowSummaries && translator.HasSummaries)
                    throw new StiCrystalFormulaException($"A summary cannot be evaluated in {place}");

                return expression;
            }
            catch (StiCrystalFormulaException e)
            {
                warningList.Add(StiWarning.GetWarningFormula(place, GetWarningMessage(e)));
                return null;
            }
            finally
            {
                resolver.CurrentFieldValue = null;
            }
        }

        /// <summary>
        /// Crystal drops a record when the record selection reads a NULL field, Stimulsoft converts NULL to 0 or to
        /// the empty string and keeps the record, so the filter checks the fields before each part of the condition
        /// which reads them. The formulas of the formatting and of the suppression take NULL as the default value in
        /// Crystal, like Stimulsoft, they are not changed.
        /// </summary>
        private StiCrystalExpression ApplySelectionNullFields(string text, StiCrystalExpression expression,
            ReportDocument report)
        {
            if (expression == null || expression.Type != typeof(bool) || ConvertsNullsToDefault(report))
                return expression;

            // The parts of the condition are translated separately; a part which fails keeps the whole filter
            try
            {
                var code = StiCrystalNullFields.GetSelectionCode(StiCrystalParser.Parse(text), resolver);
                return code == null ? expression : new StiCrystalExpression(code, typeof(bool));
            }
            catch (StiCrystalFormulaException)
            {
                return expression;
            }
        }

        /// <summary>
        /// A running function works only in a text: a condition or a filter with it would not be calculated. A summary
        /// of a band works in a condition too (G0448 suppresses its groups by Sum(GroupHeaderBand1, ...) = 0), but
        /// a summary without arguments, Count() of the whole report, is not known to the compiled code of
        /// a condition: the suppression of the sections of G0318 failed the compilation of the report.
        /// </summary>
        private void CheckOutsideText(StiCrystalTranslator translator, StiCrystalExpression expression)
        {
            if (IsRunningExpression(expression.Code))
                throw new StiCrystalFormulaException("A running total can be used only in the text of a field");

            if (translator.HasSummaries && SummaryWithoutArguments.IsMatch(expression.Code))
                throw new StiCrystalFormulaException("A summary of the whole report can be used only in a text");

            WarnAboutDrillDown(translator);
        }

        private void WarnAboutDrillDown(StiCrystalTranslator translator)
        {
            const string Message = "DrillDownGroupLevel is fixed at 0 for the initial report view.";
            if (translator.UsesDrillDownGroupLevel && !warningList.Any(warning => warning.Message == Message))
                warningList.Add(new StiWarning(Message, "Interactive group drill-down is not imported."));
        }

        /// <summary>
        /// The value of a field object with a formula which has summaries is the expression of the formula: the
        /// variable of such a formula doesn't keep its value.
        /// </summary>
        private StiCrystalReference GetInlineFieldValue(StiCrystalReference currentFieldValue)
        {
            if (currentFieldValue == null)
                return null;

            var formula = formulaFields.Values.FirstOrDefault(f => f.Variable.Name == currentFieldValue.Expression);
            if (formula?.InlineExpression == null)
                return currentFieldValue;

            var reference = resolver.GetReference(formula.Name);
            var type = reference?.Type ?? currentFieldValue.Type;
            return new StiCrystalReference("(" + formula.InlineExpression + ")", type);
        }

        /// <summary>
        /// The formula of the suppression becomes a condition which disables the component when it is true. The formula
        /// of a section or of an object overrides its own checkbox Suppress, so the component is enabled; the formula
        /// of an area doesn't override the checkbox of the section.
        /// </summary>
        private void AddSuppressCondition(StiComponent component, string text, string place, bool defaultSuppress,
            StiCrystalReference currentFieldValue = null, bool overridesSuppress = true)
        {
            if (string.IsNullOrWhiteSpace(text))
                return;

            pendingTranslations.Add(() =>
                ApplySuppressCondition(component, text, place, defaultSuppress, currentFieldValue, overridesSuppress));
        }

        /// <summary>
        /// Crystal suppresses a section by the section itself and by its area: a band is hidden by the checkbox of
        /// either of them, and it gets the conditions of the formulas of both. A formula overrides the checkbox of its
        /// own level only.
        /// </summary>
        private void ApplySectionSuppress(StiBand band, Section section, Area area)
        {
            sectionSuppression.TryGetValue(section.Name, out var sectionFormula);
            areaSuppression.TryGetValue(section.Name, out var areaFormula);

            var sectionSuppressed = section.SectionFormat.EnableSuppress;
            var areaSuppressed = area != null && area.AreaFormat.EnableSuppress;
            if ((sectionSuppressed && sectionFormula == null) || (areaSuppressed && areaFormula == null))
            {
                band.Brush = new StiHatchBrush(HatchStyle.BackwardDiagonal, Color.DarkGray, Color.White);
                band.Enabled = false;

                var dataBand = band as StiDataBand;
                if (dataBand != null)
                    dataBand.CalcInvisible = true;

                suppressedBands.Add(band);
                return;
            }

            AddSuppressCondition(band, sectionFormula, band.Name, sectionSuppressed);
            AddSuppressCondition(band, areaFormula, area?.Name, areaSuppressed, overridesSuppress: false);
        }

        private static Area GetArea(ReportDocument report, Section section)
        {
            foreach (Area area in report.ReportDefinition.Areas)
            {
                foreach (Section item in area.Sections)
                {
                    if (item.Name == section.Name)
                        return area;
                }
            }

            return null;
        }

        private static string GetSuppressFormula(Ras.SectionAreaFormatConditionFormulas formulas)
        {
            var text = formulas?[Ras.CrSectionAreaFormatConditionFormulaTypeEnum
                .crSectionAreaConditionFormulaTypeEnableSuppress]?.Text;
            return string.IsNullOrWhiteSpace(text) ? null : text;
        }

        private void ApplySuppressCondition(StiComponent component, string text, string place, bool defaultSuppress,
            StiCrystalReference currentFieldValue, bool overridesSuppress)
        {
            var expression = TranslateFormula(text, place, currentFieldValue: currentFieldValue,
                defaultSuppress: defaultSuppress);
            if (expression == null)
                return;

            if (expression.Type != typeof(bool))
            {
                warningList.Add(StiWarning.GetWarningFormula(place, "The condition is not boolean"));
                return;
            }

            // When the formula is set, Crystal ignores the checkbox Suppress, but the engine still reports
            // the checkbox: the component is enabled and the condition decides
            if (overridesSuppress)
                component.Enabled = true;

            SuppressWhen(component, expression.Code);
        }

        private static void SuppressWhen(StiComponent component, string condition)
        {
            component.Conditions.Add(new StiCondition
            {
                Item = StiFilterItem.Expression,
                Expression = condition,
                Enabled = false,
                Permissions = StiConditionPermissions.None
            });

            var dataBand = component as StiDataBand;
            if (dataBand != null)
                dataBand.CalcInvisible = true;
        }

        /// <summary>
        /// Record selection can restrict the query. Saved data selection is local to the already retrieved rows.
        /// Group selection works at print time and must leave the rows available to the report totals.
        /// </summary>
        private void AddRecordSelection(StiDataBand dataBand, ReportDocument report)
        {
            pendingTranslations.Add(() =>
            {
                var record = ApplyRowSelection(dataBand, report, "Record Selection",
                    () => report.RecordSelectionFormula, pushToSql: true);

                // Saved data selection was added after XI R2.
                if (StiCrystalVersion.Loaded.Major >= StiCrystalVersion.Crystal2008)
                {
                    ApplyRowSelection(dataBand, report, "Saved Data Selection",
                        () => report.DataDefinition.SavedDataSelectionFormula, pushToSql: false);
                }

                ApplyGroupSelection(report, record);
            });
        }

        private string ReadSelection(string place, Func<string> read)
        {
            try
            {
                return read();
            }
            catch (Exception e)
            {
                warningList.Add(StiWarning.GetWarningFormula(place, e.Message));
                return null;
            }
        }

        private string ApplyRowSelection(StiDataBand dataBand, ReportDocument report, string place,
            Func<string> read, bool pushToSql)
        {
            var text = ReadSelection(place, read);
            if (string.IsNullOrWhiteSpace(text))
                return null;

            var expression = TranslateFormula(text, place, allowSummaries: false);
            if (expression == null)
                return null;

            if (expression.Type != typeof(bool))
            {
                warningList.Add(StiWarning.GetWarningFormula(place, "The filter is not boolean"));
                return null;
            }

            expression = ApplySelectionNullFields(text, expression, report);
            dataBand.Filters.Add(new StiFilter(expression.Code));
            dataBand.FilterMode = StiFilterMode.And;
            dataBand.FilterOn = true;

            if (pushToSql)
                AddSqlSelection(dataBand, text);

            AddChartRecordSelection(expression.Code);
            AddCrossTabRecordSelection(dataBand, expression.Code);
            return text;
        }

        /// <summary>
        /// Only a predicate constant throughout the group can be applied to all its bands. A condition on a
        /// nested group could hide a parent header or footer even when a sibling group is still visible.
        /// </summary>
        private void ApplyGroupSelection(ReportDocument report, string record)
        {
            const string Place = "Group Selection";
            var text = ReadSelection(Place, () => report.DataDefinition.GroupSelectionFormula);
            if (string.IsNullOrWhiteSpace(text))
                return;

            var expression = TranslateFormula(text, Place);
            if (expression == null)
                return;

            var predicate = StiCrystalParser.Parse(text);

            // Some reports repeat a field = parameter test in both selections. Once it is a required
            // condition of the row filter, every surviving row already satisfies it (G892-G896).
            if (record != null && predicate.Kind == StiCrystalNodeKind.Binary && predicate.Text == "=" &&
                predicate.Children.All(c => c.Kind == StiCrystalNodeKind.Reference) &&
                HasRequiredEquality(StiCrystalParser.Parse(record), predicate))
                return;

            var key = groupFields.Count == 1 ? ((DictionaryEntry)groupFields[0]).Key as string : null;
            if (expression.Type != typeof(bool) || key == null || resolver.GetGroupFields(key, null) == null ||
                string.IsNullOrEmpty(resolver.GetReference(key)?.DataSourceName) ||
                specifiedGroupNames.ContainsKey(key) || !IsGroupPredicate(predicate, key))
            {
                warningList.Add(StiWarning.GetWarningFormula(Place,
                    "Only conditions on a single group key and its summaries can be applied at print time"));
                return;
            }

            expression = ApplySelectionNullFields(text, expression, report);
            var condition = "!(" + expression.Code + ")";

            foreach (var band in formulaPage.Components.OfType<StiBand>())
            {
                var master = (band as StiChildBand)?.GetMaster() ?? band;
                if (master is StiGroupHeaderBand || master is StiGroupFooterBand || master is StiDataBand)
                    SuppressWhen(band, condition);
            }
        }

        private static bool HasRequiredEquality(StiCrystalNode node, StiCrystalNode predicate)
        {
            if (node.Kind != StiCrystalNodeKind.Binary)
                return false;

            if (node.Text == "and")
                return node.Children.Any(child => HasRequiredEquality(child, predicate));

            return node.Text == "=" && node.Children.All(c => c.Kind == StiCrystalNodeKind.Reference) &&
                node.Children[0].Text == predicate.Children[0].Text &&
                node.Children[1].Text == predicate.Children[1].Text;
        }

        private bool IsGroupPredicate(StiCrystalNode node, string key)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.Boolean:
                case StiCrystalNodeKind.Number:
                case StiCrystalNodeKind.Date:
                case StiCrystalNodeKind.String:
                    return true;

                case StiCrystalNodeKind.Reference:
                    return node.Text.StartsWith("?") ||
                        string.Equals(node.Text, key, StringComparison.OrdinalIgnoreCase);

                case StiCrystalNodeKind.Unary:
                case StiCrystalNodeKind.Binary:
                case StiCrystalNodeKind.Range:
                case StiCrystalNodeKind.Array:
                case StiCrystalNodeKind.If:
                    return node.Children.All(child => IsGroupPredicate(child, key));

                case StiCrystalNodeKind.Call:
                    var args = node.Children;
                    if (args.Count != 2 || args[0].Kind != StiCrystalNodeKind.Reference ||
                        args[1].Kind != StiCrystalNodeKind.Reference ||
                        !string.Equals(args[1].Text, key, StringComparison.OrdinalIgnoreCase) ||
                        string.IsNullOrEmpty(resolver.GetReference(args[0].Text)?.DataSourceName))
                        return false;

                    // Count in Stimulsoft includes NULL rows, so it cannot stand for a Crystal count of a field.
                    switch (node.Text.ToLowerInvariant())
                    {
                        case "sum":
                        case "minimum":
                        case "maximum":
                        case "average":
                            return true;
                    }

                    return false;

                default:
                    return false;
            }
        }

        /// <summary>
        /// A field object with a formula which has summaries shows the expression itself, not the variable.
        /// </summary>
        private void AddFormulaFieldText(StiText text, string formulaName)
        {
            formulaTexts[text] = formulaName;
            pendingTranslations.Add(() =>
            {
                StiCrystalFormulaField formula;
                if (!formulaFields.TryGetValue(formulaName, out formula))
                    return;

                if (formula.InlineExpression != null)
                    text.Text = "{" + formula.InlineExpression + "}";

                ApplyNullFields(text, resolver.GetReference(formulaName)?.NullFields);
            });
        }

        /// <summary>
        /// Crystal prints nothing for a formula which reads a NULL field, so the text shows an empty string then.
        /// </summary>
        private static void ApplyNullFields(StiText text, List<StiCrystalReference> fields)
        {
            var value = text.Text?.Value;
            if (fields == null || fields.Count == 0 || string.IsNullOrEmpty(value) || !value.StartsWith("{") ||
                !value.EndsWith("}") || value.LastIndexOf('{') != 0)
                return;

            var condition = string.Join(" || ", fields.Select(f => f.GetIsNullCode()));

            text.Text = $"{{IIF({condition}, \"\", {value.Substring(1, value.Length - 2)})}}";
        }

        /// <summary>
        /// CurrentFieldValue of a formula of a field object is the expression of the field.
        /// </summary>
        private static StiCrystalReference GetCurrentFieldValue(ReportObject obj, StiComponent component)
        {
            var fieldObject = obj as FieldObject;
            var text = (component as StiText)?.Text?.Value;
            if (fieldObject == null || text == null || !text.StartsWith("{") || !text.EndsWith("}") ||
                text.IndexOf('{', 1) >= 0)
                return null;

            try
            {
                var expression = text.Substring(1, text.Length - 2);
                var type = ConvertType(fieldObject.DataSource.ValueType);

                // The numeric summaries of Stimulsoft return decimal, as the translator types them: G2755 compared
                // its Sum, taken as a double, with a double and failed the compilation
                var summary = fieldObject.DataSource as SummaryFieldDefinition;
                if (summary != null && type == typeof(double) &&
                    summary.Operation != SummaryOperation.SampleStandardDeviation &&
                    summary.Operation != SummaryOperation.PopStandardDeviation)
                {
                    type = typeof(decimal);
                }

                return new StiCrystalReference(expression, type);
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>
        /// The type of the variable of a parameter with a range of values.
        /// </summary>
        private static Type GetRangeType(Type type)
        {
            if (type == typeof(DateTime))
                return typeof(DateTimeRange);

            if (type == typeof(double))
                return typeof(DoubleRange);

            if (type == typeof(decimal))
                return typeof(DecimalRange);

            return typeof(StringRange);
        }

        /// <summary>
        /// The type of the variable of a parameter with several values.
        /// </summary>
        private static Type GetListType(Type type)
        {
            if (type == typeof(DateTime))
                return typeof(DateTimeList);

            if (type == typeof(double))
                return typeof(DoubleList);

            if (type == typeof(decimal))
                return typeof(DecimalList);

            if (type == typeof(bool))
                return typeof(BoolList);

            return typeof(StringList);
        }

        /// <summary>
        /// A global or shared variable of the formulas becomes a variable of the dictionary which the formulas assign;
        /// the same name gives the same variable in the report and in its subreports.
        /// </summary>
        private StiCrystalReference GetGlobalVariable(string name, Type type)
        {
            if (globalVariables == null)
                globalVariables = new Dictionary<string, StiCrystalReference>(StringComparer.OrdinalIgnoreCase);

            StiCrystalReference reference;
            if (globalVariables.TryGetValue(name, out reference))
                return reference;

            var variableName = CreateMemberName(name);

            var variable = new StiVariable("Crystal Variables")
            {
                Name = variableName,
                Alias = name,
                Type = type,
                ReadOnly = false,
                InitBy = StiVariableInitBy.Value
            };

            if (type == typeof(double) || type == typeof(decimal))
                variable.Value = "0";

            // The code of the report takes the value as it is, and False is not a literal of C#
            else if (type == typeof(bool))
                variable.Value = "false";

            else if (type == typeof(string))
                variable.Value = string.Empty;

            stimulReport.Dictionary.Variables.Add(variable);

            reference = new StiCrystalReference(variableName, type);
            globalVariables[name] = reference;
            return reference;
        }

        /// <summary>
        /// The formulas of the color, the font and the background of a field object become the conditions which
        /// apply the values of the formula.
        /// </summary>
        private void AddFormatConditions(StiComponent component, ReportObject obj, StiCrystalReference currentFieldValue)
        {
            var text = component as StiText;
            var rasField = GetRasReportObject(obj) as Ras.ISCRFieldObject;
            if (text == null || rasField == null)
                return;

            var fontFormulas = rasField.FontColor?.ConditionFormulas;
            if (fontFormulas != null)
            {
                AddFormatCondition(text, FormatColor,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeColor]?.Text,
                    currentFieldValue);

                AddFormatCondition(text, FormatStyle,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeStyle]?.Text,
                    currentFieldValue);

                AddFormatCondition(text, FormatName,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeName]?.Text,
                    currentFieldValue);

                AddFormatCondition(text, FormatSize,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeSize]?.Text,
                    currentFieldValue);

                AddFormatCondition(text, FormatUnderline,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeUnderline]?.Text,
                    currentFieldValue);

                AddFormatCondition(text, FormatStrikeout,
                    fontFormulas[Ras.CrFontColorConditionFormulaTypeEnum.crFontColorConditionFormulaTypeStrikeout]?.Text,
                    currentFieldValue);
            }

            var borderFormulas = rasField.Border?.ConditionFormulas;
            if (borderFormulas != null)
            {
                var backColor = Ras.CrBorderConditionFormulaTypeEnum.crBorderConditionFormulaTypeBackgroundColor;
                AddFormatCondition(text, FormatBackColor, borderFormulas[backColor]?.Text, currentFieldValue);
            }
        }

        private void AddFormatCondition(StiText text, string kind, string formula, StiCrystalReference currentFieldValue)
        {
            if (string.IsNullOrWhiteSpace(formula))
                return;

            pendingTranslations.Add(() => ApplyFormatCondition(text, kind, formula, currentFieldValue));
        }

        /// <summary>
        /// A formula of formatting gives a value, a condition of Stimulsoft applies a fixed style. So every constant
        /// value of the formula gets its own condition "the formula gives this value", and the condition applies
        /// this value only, through the permissions of the condition. DefaultAttribute keeps the style of the text.
        /// </summary>
        private void ApplyFormatCondition(StiText text, string kind, string formula,
            StiCrystalReference currentFieldValue)
        {
            var place = $"{text.Name}.{kind}";
            resolver.CurrentFieldValue = GetInlineFieldValue(currentFieldValue);
            try
            {
                var node = StiCrystalFunctionInliner.Inline(StiCrystalParser.Parse(formula), resolver);

                // A formula of comments only, often the template of Crystal "This conditional formatting formula
                // must return one of the following Color Constants", changes nothing
                if (node.Kind == StiCrystalNodeKind.Sequence && node.Children.Count == 0)
                    return;

                var translator = new StiCrystalTranslator(resolver);
                if (kind == FormatUnderline || kind == FormatStrikeout)
                {
                    var expression = translator.Translate(node);
                    if (expression == null || expression.Type != typeof(bool))
                        throw new StiCrystalFormulaException("The formula is not boolean");

                    CheckOutsideText(translator, expression);

                    var style = kind == FormatUnderline ? FontStyle.Underline : FontStyle.Strikeout;
                    text.Conditions.Add(new StiCondition
                    {
                        Item = StiFilterItem.Expression,
                        Expression = expression.Code,
                        Font = new Font(text.Font, text.Font.Style | style),
                        Permissions = kind == FormatUnderline
                            ? StiConditionPermissions.FontStyleUnderline
                            : StiConditionPermissions.FontStyleStrikeout
                    });
                    return;
                }

                var values = StiCrystalTranslator.GetResultConstants(node);
                if (values.Count == 0)
                {
                    node = InlineResultFormulas(node, 0);
                    values = StiCrystalTranslator.GetResultConstants(node);
                }

                if (values.Count == 0)
                    throw new StiCrystalFormulaException("The formula has no constant values");

                foreach (var value in values)
                {
                    if (!(value is string) && (double)value == StiCrystalFormatConstants.DefaultAttribute)
                        continue;

                    var condition = CreateFormatCondition(text, kind, value);
                    if (condition == null)
                        continue;

                    var expression = translator.TranslateEquals(node, value);
                    if (expression == null || expression.Code == "false")
                        continue;

                    CheckOutsideText(translator, expression);
                    condition.Item = StiFilterItem.Expression;
                    condition.Expression = expression.Code;
                    text.Conditions.Add(condition);
                }
            }
            catch (StiCrystalFormulaException e)
            {
                warningList.Add(StiWarning.GetWarningFormula(place, GetWarningMessage(e)));
            }
            finally
            {
                resolver.CurrentFieldValue = null;
            }
        }

        /// <summary>
        /// Creates the condition which applies one value of a formula of formatting.
        /// </summary>
        private static StiCondition CreateFormatCondition(StiText text, string kind, object value)
        {
            var font = text.Font;
            switch (kind)
            {
                case FormatColor:
                    return new StiCondition
                    {
                        TextColor = StiCrystalFormatConstants.ToColor((int)(double)value),
                        Permissions = StiConditionPermissions.TextColor
                    };

                case FormatBackColor:
                    return new StiCondition
                    {
                        BackColor = StiCrystalFormatConstants.ToColor((int)(double)value),
                        Permissions = StiConditionPermissions.BackColor
                    };

                case FormatStyle:
                    var style = StiCrystalFormatConstants.ToFontStyle((int)(double)value) |
                        (font.Style & (FontStyle.Underline | FontStyle.Strikeout));

                    return new StiCondition
                    {
                        Font = new Font(font, style),
                        Permissions = StiConditionPermissions.FontStyleBold | StiConditionPermissions.FontStyleItalic
                    };

                case FormatName:
                    var name = value as string;
                    if (string.IsNullOrWhiteSpace(name))
                        return null;

                    return new StiCondition
                    {
                        Font = new Font(name, font.Size, font.Style),
                        Permissions = StiConditionPermissions.Font
                    };

                case FormatSize:
                    var size = value is string ? 0 : (float)(double)value;
                    if (size <= 0)
                        return null;

                    return new StiCondition
                    {
                        Font = new Font(font.FontFamily, size, font.Style),
                        Permissions = StiConditionPermissions.FontSize
                    };
            }

            return null;
        }

        /// <summary>
        /// Reads the formula of the suppression of a report object through the object model of the RAS.
        /// </summary>
        private string GetSuppressFormula(ReportObject obj)
        {
            var rasObject = GetRasReportObject(obj);
            var formulas = rasObject?.Format?.ConditionFormulas;
            if (formulas == null)
                return null;

            var formula = formulas[
                Ras.CrObjectFormatConditionFormulaTypeEnum.crObjectFormatConditionFormulaTypeEnableSuppress];
            return formula?.Text;
        }
        #endregion

        #region Handlers.Formulas
        private void Resolver_ReferenceResolving(string name)
        {
            StiCrystalFormulaField formula;
            if (formulaFields.TryGetValue(name, out formula))
                TranslateFormulaField(formula);
        }
        #endregion
    }
}
