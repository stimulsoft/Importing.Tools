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
using System.Globalization;
using System.Linq;
using System.Text;

namespace Import.CrystalReports.Formulas
{
    /// <summary>
    /// Translates a formula in Crystal syntax to a C# expression of a Stimulsoft report. The expression uses only
    /// the subset of C# which both the compiler and the parser of the interpretation mode understand: the operators,
    /// the ternary operator, the casts, the members of the base types and the functions of the dictionary.
    /// A formula of several statements is translated if the statements only declare and assign local variables:
    /// the values of the variables are substituted into the last expression. A global or shared variable becomes
    /// a variable of the dictionary, its assignment is (Variable = value). Both modes accept an assignment in
    /// parentheses inside an expression and evaluate only the chosen branch of the ternary operator, so the
    /// statements with assignments before the value of the formula become (T)Choose(n, statement, ..., value):
    /// Choose evaluates its arguments in order and returns the last one. The parser of the interpretation mode
    /// evaluates both operands of &amp;&amp; and ||, so an assignment after and or or is not translated.
    /// </summary>
    public partial class StiCrystalTranslator
    {
        #region Consts
        private const int MaxChooseValues = 25;

        /// <summary>
        /// The last item of Split which is cut out by the positions of the delimiters.
        /// </summary>
        private const int MaxSplitItem = 20;

        /// <summary>
        /// The words which set the time of evaluation of a formula; Stimulsoft has no such notion, they are skipped.
        /// </summary>
        private static readonly string[] EvaluationTimeWords =
        {
            "whileprintingrecords", "whilereadingrecords", "beforereadingrecords"
        };
        #endregion

        #region Fields
        private readonly IStiCrystalResolver resolver;
        private Dictionary<string, StiCrystalExpression> variables;

        /// <summary>
        /// The number of the assignments of global variables translated so far: a part of a formula contains an
        /// assignment when the number grows while it is translated.
        /// </summary>
        private int assignmentCount;
        #endregion

        #region Properties
        /// <summary>
        /// True if the last translated formula contains a summary, like Sum or Count. Such an expression works only
        /// in the text of a component, so it is placed there instead of a variable.
        /// </summary>
        public bool HasSummaries { get; private set; }

        internal bool UsesDrillDownGroupLevel { get; private set; }

        /// <summary>
        /// The original Suppress checkbox, or null outside a suppression formula.
        /// </summary>
        internal bool? DefaultSuppress { get; set; }

        /// <summary>
        /// True if the last translated formula assigns a global variable. Crystal calculates such a formula even in
        /// a suppressed section, so the section is not disabled.
        /// </summary>
        public bool HasAssignments => assignmentCount > 0;

        /// <summary>
        /// True if the text of the formula is in Basic syntax, otherwise in Crystal syntax.
        /// </summary>
        public bool IsBasic { get; set; }
        #endregion

        #region Methods
        /// <summary>
        /// Translates the formula. Returns null for an empty formula, for example the one of comments only.
        /// Throws StiCrystalFormulaException if the formula can't be translated.
        /// </summary>
        public StiCrystalExpression Translate(string formula)
        {
            return Translate(StiCrystalParser.Parse(formula, IsBasic));
        }

        /// <summary>
        /// Translates the parsed formula. Returns null for an empty formula.
        /// </summary>
        public StiCrystalExpression Translate(StiCrystalNode node)
        {
            node = StiCrystalFunctionInliner.Inline(node, resolver);
            HasSummaries = false;
            UsesDrillDownGroupLevel = false;
            assignmentCount = 0;
            variables = new Dictionary<string, StiCrystalExpression>(StringComparer.OrdinalIgnoreCase);

            if (node.Kind == StiCrystalNodeKind.Sequence && node.Children.Count == 0)
                return null;

            var result = node.Kind == StiCrystalNodeKind.Sequence ? TranslateSequence(node) : TranslateStatement(node);
            if (result == null)
                throw new StiCrystalFormulaException("The formula has no value");

            if (result.IsArray || result.IsRange)
                throw new StiCrystalFormulaException("The value of the formula is an array or a range");

            return result;
        }

        /// <summary>
        /// Translates the formula and converts a number to the specified type of the result, if it is known.
        /// </summary>
        public StiCrystalExpression Translate(string formula, Type resultType)
        {
            var result = Translate(formula);
            if (result == null || resultType == null || resultType == typeof(object) || result.Type == resultType)
                return result;

            if (IsNumber(resultType) && IsNumber(result.Type))
            {
                var needsCast = result.Type == typeof(double) && IsInteger(resultType) ||
                    result.Type == typeof(decimal) || resultType == typeof(decimal);

                var code = needsCast
                    ? $"({GetTypeName(resultType)}){result.ToOperand()}"
                    : result.Code;

                return new StiCrystalExpression(code, resultType)
                {
                    Reference = result.Reference,
                    IsAssignment = result.IsAssignment
                };
            }

            return result;
        }

        /// <summary>
        /// Translates the statements in order and returns the value of the last one. The statements before it
        /// which assign global variables are evaluated first by Choose; the other statements have no effect, the
        /// values of the local variables are substituted. An assignment followed by the reading of the same
        /// variable is the assignment itself, it gives the same value.
        /// </summary>
        private StiCrystalExpression TranslateSequence(StiCrystalNode node)
        {
            var effects = new List<StiCrystalExpression>();
            StiCrystalExpression result = null;
            var resultHasAssignment = false;
            foreach (var statement in node.Children)
            {
                var count = assignmentCount;
                var value = TranslateStatement(statement);
                if (value == null)
                    continue;

                if (resultHasAssignment)
                    effects.Add(result);

                result = value;
                resultHasAssignment = assignmentCount > count;
            }

            if (result == null || effects.Count == 0)
                return result;

            var lastEffect = effects[effects.Count - 1];
            if (!resultHasAssignment && lastEffect.IsAssignment && result.Code == lastEffect.AssignedVariable)
            {
                effects.RemoveAt(effects.Count - 1);
                result = lastEffect;
                if (effects.Count == 0)
                    return result;
            }

            if (result.IsArray || result.IsRange)
                throw new StiCrystalFormulaException("The value of the formula is an array or a range", node.Position);

            var code = CreateChoose(effects.Concat(new[] { result }).Select(e => e.ToOperand()).ToList());
            if (result.Type != typeof(object))
                code = $"({GetTypeName(result.Type)}){code}";

            return new StiCrystalExpression(code, result.Type);
        }

        /// <summary>
        /// Choose of the values which returns the last one. The parser of the interpretation mode knows Choose of up
        /// to 25 values, so the rest goes into a nested Choose, the last value of the outer one.
        /// </summary>
        private static string CreateChoose(List<string> values)
        {
            if (values.Count <= MaxChooseValues)
                return $"Choose({values.Count}, {string.Join(", ", values)})";

            var head = values.Take(MaxChooseValues - 1);
            var rest = CreateChoose(values.Skip(MaxChooseValues - 1).ToList());
            return $"Choose({MaxChooseValues}, {string.Join(", ", head)}, {rest})";
        }

        /// <summary>
        /// Translates a statement; returns null for a statement without a value, like WhilePrintingRecords.
        /// </summary>
        private StiCrystalExpression TranslateStatement(StiCrystalNode node)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.Identifier:
                    if (EvaluationTimeWords.Contains(node.Text.ToLowerInvariant()))
                        return null;

                    break;

                case StiCrystalNodeKind.Call:
                    if (string.Equals(node.Text, "EvaluateAfter", StringComparison.OrdinalIgnoreCase))
                        return null;

                    break;

                case StiCrystalNodeKind.Declare:
                    return TranslateDeclaration(node);

                case StiCrystalNodeKind.Assign:
                    return TranslateAssignment(node);

                case StiCrystalNodeKind.Sequence:
                    return TranslateSequence(node);

                case StiCrystalNodeKind.For:
                    return TranslateAssignment(LowerRepeatLoop(node));
            }

            return TranslateNode(node);
        }

        /// <summary>
        /// A formula is one expression in Stimulsoft, so a loop has no general form. The loop which draws a bar
        /// of characters does have one: For i := 0 To Percent Do (Bar := Bar + ChrW(110); i := i + 5) appends the
        /// same text a number of times, which is Bar := Bar + ReplicateString(text, count). The body may move the
        /// counter too, Crystal adds the step after it, so the counter grows by the step plus this number.
        /// </summary>
        private static StiCrystalNode LowerRepeatLoop(StiCrystalNode node)
        {
            var counter = node.Text;
            var from = node.Children[0];
            var to = node.Children[1];
            var body = node.Children[3];
            var statements = body.Kind == StiCrystalNodeKind.Sequence ? body.Children : new List<StiCrystalNode> { body };

            StiCrystalNode target = null;
            StiCrystalNode text = null;
            var advance = GetLoopNumber(node.Children[2]);
            var hasAdvance = false;
            foreach (var statement in statements)
            {
                var value = statement.Kind == StiCrystalNodeKind.Assign ? statement.Children[1] : null;
                var name = value != null && statement.Children[0].Kind == StiCrystalNodeKind.Identifier
                    ? statement.Children[0].Text
                    : null;
                var isAppend = name != null && value.Kind == StiCrystalNodeKind.Binary &&
                    (value.Text == "+" || value.Text == "&") && IsIdentifier(value.Children[0], name);

                if (isAppend && IsIdentifier(statement.Children[0], counter) && !hasAdvance)
                {
                    advance += GetLoopNumber(value.Children[1]);
                    hasAdvance = true;
                }

                else if (isAppend && target == null && !UsesIdentifier(value.Children[1], counter) &&
                    !UsesIdentifier(value.Children[1], name))
                {
                    target = statement.Children[0];
                    text = value.Children[1];
                }

                else
                    advance = double.NaN;
            }

            if (target == null || double.IsNaN(advance) || advance <= 0)
                throw new StiCrystalFormulaException("Only a loop For which appends the same text is supported",
                    node.Position);

            var position = node.Position;
            var step = new StiCrystalNode(StiCrystalNodeKind.Number, advance.ToString(CultureInfo.InvariantCulture),
                position);
            var passes = new StiCrystalNode(StiCrystalNodeKind.Binary, "+", position,
                new StiCrystalNode(StiCrystalNodeKind.Call, "Truncate", position,
                    new StiCrystalNode(StiCrystalNodeKind.Binary, "/", position,
                        new StiCrystalNode(StiCrystalNodeKind.Binary, "-", position, to, from), step)),
                new StiCrystalNode(StiCrystalNodeKind.Number, "1", position));
            var count = new StiCrystalNode(StiCrystalNodeKind.If, null, position,
                new StiCrystalNode(StiCrystalNodeKind.Binary, "<", position, to, from),
                new StiCrystalNode(StiCrystalNodeKind.Number, "0", position), passes);
            var repeated = new StiCrystalNode(StiCrystalNodeKind.Call, "ReplicateString", position, text, count);

            return new StiCrystalNode(StiCrystalNodeKind.Assign, ":=", position, target,
                new StiCrystalNode(StiCrystalNodeKind.Binary, "+", position,
                    new StiCrystalNode(StiCrystalNodeKind.Identifier, target.Text, position), repeated));
        }

        /// <summary>
        /// The step of a loop or the number which its body adds to the counter; NaN if it is not a constant.
        /// </summary>
        private static double GetLoopNumber(StiCrystalNode node)
        {
            double number;
            return node.Kind == StiCrystalNodeKind.Number && double.TryParse(node.Text, NumberStyles.Float,
                CultureInfo.InvariantCulture, out number)
                ? number
                : double.NaN;
        }

        private static bool IsIdentifier(StiCrystalNode node, string name)
        {
            return node.Kind == StiCrystalNodeKind.Identifier &&
                string.Equals(node.Text, name, StringComparison.OrdinalIgnoreCase);
        }

        private static bool UsesIdentifier(StiCrystalNode node, string name)
        {
            return node != null && (IsIdentifier(node, name) || node.Children.Any(c => UsesIdentifier(c, name)));
        }

        private StiCrystalExpression TranslateDeclaration(StiCrystalNode node)
        {
            if (node.IsArrayVariable || node.IsRangeVariable)
                throw new StiCrystalFormulaException($"The array variable {node.Text} is not supported", node.Position);

            var type = GetVariableType(node.VariableType);
            if (node.Scope != "local")
                return TranslateGlobalDeclaration(node, type);

            var value = node.Children.Count > 0 ? TranslateNode(node.Children[0]) : GetDefaultValue(type);
            RequireNoAssignment(value, node);

            variables[node.Text] = Parenthesize(value);
            return value;
        }

        /// <summary>
        /// A global or shared variable lives in the dictionary of the report and keeps its value between formulas.
        /// The declaration without a value only reads the variable.
        /// </summary>
        private StiCrystalExpression TranslateGlobalDeclaration(StiCrystalNode node, Type type)
        {
            var reference = resolver.ResolveVariable(node.Text, type);
            if (reference == null)
                throw new StiCrystalFormulaException($"The {node.Scope} variable {node.Text} is not supported",
                    node.Position);

            var variable = new StiCrystalExpression(reference.Expression, reference.Type, isAtomic: true)
            {
                AssignedVariable = reference.Expression
            };

            variables[node.Text] = variable;
            if (node.Children.Count == 0)
                return variable;

            return CreateAssignment(variable, TranslateNode(node.Children[0]), node);
        }

        private StiCrystalExpression TranslateAssignment(StiCrystalNode node)
        {
            var target = node.Children[0];
            StiCrystalExpression variable;
            if (target.Kind != StiCrystalNodeKind.Identifier || !variables.TryGetValue(target.Text, out variable))
                throw new StiCrystalFormulaException("Only an assignment of a declared variable is supported",
                    node.Position);

            var value = TranslateNode(node.Children[1]);
            if (variable.AssignedVariable != null)
                return CreateAssignment(variable, value, node);

            RequireNoAssignment(value, node);
            variables[target.Text] = Parenthesize(value);
            return value;
        }

        private StiCrystalExpression CreateAssignment(StiCrystalExpression variable, StiCrystalExpression value,
            StiCrystalNode node)
        {
            RequireNoAssignment(value, node);
            assignmentCount++;

            var converted = Coerce(value, variable.Type);
            if (converted.Type != variable.Type && !(IsNumber(variable.Type) && IsNumber(converted.Type)))
                throw new StiCrystalFormulaException($"Can't assign {value.Type.Name} to {variable.Type.Name}",
                    node.Position);

            if (IsNumber(variable.Type) && converted.Type != variable.Type)
                converted = new StiCrystalExpression($"({GetTypeName(variable.Type)}){converted.ToOperand()}",
                    variable.Type);

            return new StiCrystalExpression($"{variable.AssignedVariable} = {converted.Code}", variable.Type)
            {
                IsAssignment = true,
                AssignedVariable = variable.AssignedVariable
            };
        }

        /// <summary>
        /// An assignment can't be the value of a local variable, which is substituted into the expressions and would
        /// assign once for each use, or the value of another assignment.
        /// </summary>
        private static void RequireNoAssignment(StiCrystalExpression value, StiCrystalNode node)
        {
            if (value != null && value.IsAssignment)
                throw new StiCrystalFormulaException("An assignment of a global variable inside an expression " +
                    "is not supported", node.Position);
        }

        /// <summary>
        /// The value of a variable is substituted into the following expressions, so it must be an operand.
        /// </summary>
        private static StiCrystalExpression Parenthesize(StiCrystalExpression value)
        {
            if (value.IsAtomic || value.IsArray || value.IsRange)
                return value;

            return new StiCrystalExpression("(" + value.Code + ")", value.Type, isAtomic: true)
            {
                Reference = value.Reference,
                HasWidePower = value.HasWidePower,
                Literal = value.Literal
            };
        }

        private StiCrystalExpression TranslateNode(StiCrystalNode node)
        {
            switch (node.Kind)
            {
                case StiCrystalNodeKind.Number:
                    return TranslateNumber(node);

                case StiCrystalNodeKind.String:
                    return new StiCrystalExpression(ToCSharpString(node.Text), typeof(string), isAtomic: true)
                    {
                        Literal = node.Text
                    };

                case StiCrystalNodeKind.Boolean:
                    return new StiCrystalExpression(node.Text, typeof(bool), isAtomic: true);

                case StiCrystalNodeKind.Date:
                    return TranslateDate(node);

                case StiCrystalNodeKind.Reference:
                    return TranslateReference(node);

                case StiCrystalNodeKind.Identifier:
                    return TranslateIdentifier(node);

                case StiCrystalNodeKind.Call:
                    return TranslateCall(node.Text, node.Children, node.Position);

                case StiCrystalNodeKind.Unary:
                    return TranslateUnary(node);

                case StiCrystalNodeKind.Binary:
                    return TranslateBinary(node);

                case StiCrystalNodeKind.If:
                    return TranslateIf(node);

                case StiCrystalNodeKind.Select:
                    return TranslateSelect(node);

                case StiCrystalNodeKind.Array:
                    return StiCrystalExpression.CreateArray(node.Children.Select(TranslateNode).ToList());

                case StiCrystalNodeKind.Range:
                    return TranslateRange(node);

                case StiCrystalNodeKind.Index:
                    return TranslateIndex(node);

                case StiCrystalNodeKind.Sequence:
                case StiCrystalNodeKind.Declare:
                case StiCrystalNodeKind.Assign:
                    var value = TranslateStatement(node);
                    if (value == null)
                        throw new StiCrystalFormulaException("The statement has no value", node.Position);

                    return Parenthesize(value);
            }

            throw new StiCrystalFormulaException($"{node.Kind} is not supported", node.Position);
        }

        private static StiCrystalExpression TranslateNumber(StiCrystalNode node)
        {
            int intValue;
            if (int.TryParse(node.Text, NumberStyles.None, CultureInfo.InvariantCulture, out intValue))
                return new StiCrystalExpression(intValue.ToString(CultureInfo.InvariantCulture), typeof(int),
                    isAtomic: true);

            var value = double.Parse(node.Text, CultureInfo.InvariantCulture);
            var code = value.ToString("R", CultureInfo.InvariantCulture);
            if (code.IndexOf('E') >= 0)
                code = GetNumberWithoutExponent(value, code);

            if (code.IndexOf('.') < 0 && code.IndexOf('E') < 0)
                code += ".0";

            return new StiCrystalExpression(code, typeof(double), isAtomic: true);
        }

        /// <summary>
        /// The parser of the interpretation mode does not read the exponent: 1E-07 is the name 1E minus 07 there,
        /// so the number is written with all its digits; only a number beyond decimal keeps the exponent.
        /// </summary>
        private static string GetNumberWithoutExponent(double value, string code)
        {
            if (Math.Abs(value) >= (double)decimal.MaxValue)
                return code;

            return ((decimal)value).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// A date literal #1/31/2020# or #2020-01-31 10:30# becomes a call of DateSerial.
        /// </summary>
        private static StiCrystalExpression TranslateDate(StiCrystalNode node)
        {
            DateTime date;
            var styles = DateTimeStyles.AllowWhiteSpaces;
            if (!DateTime.TryParse(node.Text, CultureInfo.InvariantCulture, styles, out date))
                throw new StiCrystalFormulaException($"Unknown date #{node.Text}#", node.Position);

            var code = $"DateSerial({date.Year}, {date.Month}, {date.Day})";
            if (date.TimeOfDay.Ticks != 0)
                code += $".AddSeconds({(long)date.TimeOfDay.TotalSeconds})";

            return new StiCrystalExpression(code, typeof(DateTime), isAtomic: true);
        }

        private StiCrystalExpression TranslateReference(StiCrystalNode node)
        {
            var reference = resolver.ResolveReference(node.Text);
            if (reference == null)
                throw new StiCrystalFormulaException($"Unknown reference {{{node.Text}}}", node.Position)
                {
                    Reference = node.Text
                };

            if (reference.Name == null)
                reference.Name = node.Text;

            if (reference.HasSummaries)
                HasSummaries = true;

            return CreateFromReference(reference);
        }

        private static StiCrystalExpression CreateFromReference(StiCrystalReference reference)
        {
            if (reference.IsRange)
            {
                var isDate = IsDate(reference.Type);
                var fromCode = reference.Expression + (isDate ? ".FromDate" : ".From");
                var toCode = reference.Expression + (isDate ? ".ToDate" : ".To");
                var from = new StiCrystalExpression(fromCode, reference.Type, isAtomic: true);
                var to = new StiCrystalExpression(toCode, reference.Type, isAtomic: true);
                var range = StiCrystalExpression.CreateRange(from, true, to, true);
                range.Reference = reference;
                return range;
            }

            // Crystal reads the strings of a database without the trailing spaces, Stimulsoft keeps them: a column
            // of the type char, or a value with a space at the end, would compare and concatenate differently
            var code = reference.Expression;
            if (!string.IsNullOrEmpty(reference.DataSourceName) && reference.Type == typeof(string))
                code += ".TrimEnd()";

            return new StiCrystalExpression(code, reference.Type ?? typeof(object), isAtomic: true)
            {
                Reference = reference,
                IsCurrency = reference.IsCurrency
            };
        }

        private StiCrystalExpression TranslateIdentifier(StiCrystalNode node)
        {
            StiCrystalExpression variable;
            if (variables.TryGetValue(node.Text, out variable))
                return variable;

            return TranslateCall(node.Text, new List<StiCrystalNode>(), node.Position);
        }

        private StiCrystalExpression TranslateUnary(StiCrystalNode node)
        {
            if (node.Text == "-" && TryGetWidePower(node.Children[0], true, out var power))
                return power;

            var operand = TranslateNode(node.Children[0]);
            switch (node.Text)
            {
                case "not":
                    operand = ToCondition(operand);
                    RequireBoolean(operand, node);
                    return new StiCrystalExpression("!" + operand.ToOperand(), typeof(bool));

                case "-":
                    RequireNumber(operand, node);
                    return new StiCrystalExpression("-" + operand.ToOperand(), operand.Type);

                case "+":
                    RequireNumber(operand, node);
                    return operand;

                case "$":
                    RequireNumber(operand, node);
                    return Coerce(operand, typeof(decimal));
            }

            throw new StiCrystalFormulaException($"The operator {node.Text} is not supported", node.Position);
        }

        /// <summary>
        /// The interpreter converts operands of negation to decimal. For a constant power outside that
        /// range, preserve the sign in the parsed floating point literal.
        /// </summary>
        private static bool TryGetWidePower(StiCrystalNode node, bool negative, out StiCrystalExpression result)
        {
            result = null;

            if (node.Kind != StiCrystalNodeKind.Binary || node.Text != "^" ||
                node.Children.Any(child => child.Kind != StiCrystalNodeKind.Number))
                return false;

            var culture = CultureInfo.InvariantCulture;
            if (!double.TryParse(node.Children[0].Text, NumberStyles.Float, culture, out var number) ||
                !double.TryParse(node.Children[1].Text, NumberStyles.Float, culture, out var exponent))
                throw new StiCrystalFormulaException("Number out of range", node.Position);

            var value = Math.Pow(number, exponent);

            if (value < (double)decimal.MaxValue)
                return false;

            if (double.IsInfinity(value))
                throw new StiCrystalFormulaException("The power exceeds the range of a number", node.Position);

            var literal = (negative ? -value : value).ToString("R", CultureInfo.InvariantCulture);
            result = new StiCrystalExpression($"ParseDouble({ToCSharpString(literal)})", typeof(double), isAtomic: true)
            {
                HasWidePower = true
            };
            return true;
        }

        private StiCrystalExpression TranslateBinary(StiCrystalNode node)
        {
            var op = node.Text;
            var equality = TranslateStrCmpEquality(node);
            if (equality != null)
                return equality;

            var left = TranslateNode(node.Children[0]);
            var count = assignmentCount;
            var right = TranslateNode(node.Children[1]);

            switch (op)
            {
                case "and":
                case "or":
                case "xor":
                case "eqv":
                case "imp":
                    // The compilation skips the right operand of && and ||, the interpretation evaluates it
                    if (assignmentCount > count)
                        throw new StiCrystalFormulaException("An assignment of a global variable after " +
                            $"{op} is not supported", node.Position);

                    return TranslateLogical(op, left, right, node);

                case "=":
                case "<>":
                case "<":
                case ">":
                case "<=":
                case ">=":
                    return TranslateComparison(op, left, right, node);

                case "in":
                    return TranslateIn(left, right, node);

                case "startswith":
                    RequireString(left, node);

                    // StartsWith ["Alley", "Back"] is true for any of the prefixes
                    if (right.IsArray)
                    {
                        var parts = right.Items.Select(item =>
                            new StiCrystalExpression($"{left.ToOperand()}.StartsWith({item.Code})", typeof(bool)));
                        return right.Items.Count > 0
                            ? JoinConditions(parts.ToList(), " || ")
                            : new StiCrystalExpression("false", typeof(bool), isAtomic: true);
                    }

                    RequireString(right, node);
                    return new StiCrystalExpression($"{left.ToOperand()}.StartsWith({right.Code})", typeof(bool));

                case "like":
                    return TranslateLike(left, right, node);

                case "+":
                case "-":
                    return TranslateAdditive(op, left, right, node);

                case "&":
                    return new StiCrystalExpression($"{ToText(left).ToOperand()} + {ToText(right).ToOperand()}",
                        typeof(string));

                case "*":
                    return TranslateArithmetic("*", left, right, node);

                case "/":
                    return TranslateDivision(left, right, node);

                case "%":
                    var percent = TranslateDivision(left, right, node);
                    return new StiCrystalExpression($"{percent.ToOperand()} * 100", percent.Type);

                case "\\":
                    var quotient = TranslateDivision(left, right, node);
                    return new StiCrystalExpression($"Math.Truncate({quotient.Code})", quotient.Type, isAtomic: true);

                case "mod":
                    return TranslateArithmetic("%", left, right, node);

                case "^":
                    if (TryGetWidePower(node, false, out var power))
                        return power;

                    RequireNumber(left, node);
                    RequireNumber(right, node);
                    var code = $"Math.Pow({Coerce(left, typeof(double)).Code}, {Coerce(right, typeof(double)).Code})";
                    return new StiCrystalExpression(code, typeof(double), isAtomic: true);
            }

            throw new StiCrystalFormulaException($"The operator {op} is not supported", node.Position);
        }

        /// <summary>
        /// Like with the wildcards of Crystal: a pattern with the asterisks only at its ends becomes StartsWith,
        /// EndsWith, Contains or the equality (18 formulas of the corpus printed their text instead). A question mark
        /// or an asterisk inside the pattern has no simple analog and stays unsupported.
        /// </summary>
        private static StiCrystalExpression TranslateLike(StiCrystalExpression left, StiCrystalExpression right,
            StiCrystalNode node)
        {
            RequireString(left, node);

            var patterns = right.IsArray ? right.Items : new List<StiCrystalExpression> { right };
            var parts = new List<StiCrystalExpression>();
            foreach (var pattern in patterns)
            {
                var text = pattern.Literal;
                if (text == null)
                    throw new StiCrystalFormulaException("Like needs a constant pattern", node.Position);

                var core = text.Trim('*');
                if (core.IndexOfAny(new[] { '*', '?' }) >= 0)
                    throw new StiCrystalFormulaException("This pattern of Like is not supported", node.Position);

                if (core.Length == 0)
                    return new StiCrystalExpression("true", typeof(bool), isAtomic: true);

                var literal = ToCSharpString(core);
                var atStart = text.StartsWith("*");
                var atEnd = text.EndsWith("*");
                var code = atStart && atEnd ? $"{left.ToOperand()}.Contains({literal})"
                    : atStart ? $"{left.ToOperand()}.EndsWith({literal})"
                    : atEnd ? $"{left.ToOperand()}.StartsWith({literal})"
                    : $"{left.ToOperand()} == {literal}";
                parts.Add(new StiCrystalExpression(code, typeof(bool)));
            }

            return parts.Count == 1 ? parts[0] : JoinConditions(parts, " || ");
        }

        /// <summary>
        /// StrCmp(a, b) = 0 and StrCmp(a, b) <> 0 are the equality of the strings: the interpretation can't
        /// compare the order of the strings, but it can check that they are equal.
        /// </summary>
        private StiCrystalExpression TranslateStrCmpEquality(StiCrystalNode node)
        {
            if (node.Text != "=" && node.Text != "<>")
                return null;

            var call = node.Children[0];
            var zero = node.Children[1];
            var isStrCmp = call.Kind == StiCrystalNodeKind.Call && call.Children.Count == 2 &&
                string.Equals(call.Text, "StrCmp", StringComparison.OrdinalIgnoreCase);
            if (!isStrCmp || zero.Kind != StiCrystalNodeKind.Number || zero.Text != "0")
                return null;

            var first = TranslateNode(call.Children[0]);
            var second = TranslateNode(call.Children[1]);
            if (first.Type != typeof(string) || second.Type != typeof(string))
                return null;

            var op = node.Text == "=" ? "==" : "!=";
            return new StiCrystalExpression($"{first.ToOperand()} {op} {second.ToOperand()}", typeof(bool));
        }

        private static StiCrystalExpression TranslateLogical(string op, StiCrystalExpression left,
            StiCrystalExpression right, StiCrystalNode node)
        {
            left = ToCondition(left);
            right = ToCondition(right);
            RequireBoolean(left, node);
            RequireBoolean(right, node);

            switch (op)
            {
                case "and":
                    return new StiCrystalExpression($"{left.ToOperand()} && {right.ToOperand()}", typeof(bool));

                case "or":
                    return new StiCrystalExpression($"{left.ToOperand()} || {right.ToOperand()}", typeof(bool));

                case "xor":
                    return new StiCrystalExpression($"{left.ToOperand()} != {right.ToOperand()}", typeof(bool));

                case "eqv":
                    return new StiCrystalExpression($"{left.ToOperand()} == {right.ToOperand()}", typeof(bool));

                default:
                    return new StiCrystalExpression($"!{left.ToOperand()} || {right.ToOperand()}", typeof(bool));
            }
        }

        private StiCrystalExpression TranslateComparison(string op, StiCrystalExpression left,
            StiCrystalExpression right, StiCrystalNode node)
        {
            // A value equals an array when it is one of its items, as Crystal compares {field} = ["A", "B"]; the
            // array has no code of its own, so the comparison gave "field == " before
            if ((op == "=" || op == "<>") && (right.IsArray || left.IsArray))
            {
                var inArray = right.IsArray ? TranslateIn(left, right, node) : TranslateIn(right, left, node);
                return op == "=" ? inArray : new StiCrystalExpression("!" + inArray.ToOperand(), typeof(bool));
            }

            if (op == "=" && (right.IsRange || right.Reference != null && right.Reference.IsMultiValue))
                return TranslateIn(left, right, node);

            if (op == "=" && (left.IsRange || left.Reference != null && left.Reference.IsMultiValue))
                return TranslateIn(right, left, node);

            // A parameter with several values differs from a value which is none of them: {?Building} <> "" of
            // G0526 compared the list with a string and broke the compilation
            if (op == "<>" && (right.Reference?.IsMultiValue == true || left.Reference?.IsMultiValue == true))
            {
                var inList = right.Reference?.IsMultiValue == true
                    ? TranslateIn(left, right, node)
                    : TranslateIn(right, left, node);

                return new StiCrystalExpression("!" + inList.ToOperand(), typeof(bool));
            }

            var csharpOp = op == "=" ? "==" : op == "<>" ? "!=" : op;

            if (IsNumber(left.Type) && IsNumber(right.Type))
            {
                // The interpreter also narrows both operands of comparisons to decimal.
                if (left.HasWidePower || right.HasWidePower)
                {
                    if (right.Code == "0")
                        return new StiCrystalExpression($"Math.Sign({left.Code}) {csharpOp} 0", typeof(bool));

                    if (left.Code == "0")
                        return new StiCrystalExpression($"0 {csharpOp} Math.Sign({right.Code})", typeof(bool));

                    throw new StiCrystalFormulaException("This comparison exceeds the decimal range", node.Position);
                }

                var type = GetCommonNumberType(left.Type, right.Type);
                return new StiCrystalExpression(
                    $"{Coerce(left, type).ToOperand()} {csharpOp} {Coerce(right, type).ToOperand()}", typeof(bool));
            }

            // Crystal orders the strings alphabetically, not by the codes: {Product.Size} > "a" kept "K1" in Crystal
            // and dropped all the rows of G3033 by the ordinal comparison, where the capitals go first
            if (left.Type == typeof(string) && right.Type == typeof(string) && csharpOp != "==" && csharpOp != "!=")
            {
                return new StiCrystalExpression(
                    $"string.Compare({left.Code}, {right.Code}, StringComparison.CurrentCulture) {csharpOp} 0",
                    typeof(bool));
            }

            if (left.Type != right.Type && left.Type != typeof(object) && right.Type != typeof(object))
                throw new StiCrystalFormulaException($"Can't compare {left.Type.Name} and {right.Type.Name}",
                    node.Position);

            return new StiCrystalExpression($"{left.ToOperand()} {csharpOp} {right.ToOperand()}", typeof(bool));
        }

        /// <summary>
        /// The operator In checks an array, a range or a parameter with several values.
        /// </summary>
        private StiCrystalExpression TranslateIn(StiCrystalExpression left, StiCrystalExpression right,
            StiCrystalNode node)
        {
            if (right.Reference != null && right.Reference.IsMultiValue)
                return new StiCrystalExpression($"{right.Code}.Contains({left.Code})", typeof(bool));

            if (right.IsArray)
            {
                if (right.Items.Count == 0)
                    return new StiCrystalExpression("false", typeof(bool), isAtomic: true);

                var parts = right.Items.Select(item => item.IsRange
                    ? TranslateInRange(left, item, node)
                    : TranslateComparison("=", left, item, node));

                return JoinConditions(parts.ToList(), " || ");
            }

            if (right.IsRange)
                return TranslateInRange(left, right, node);

            if (left.Type == typeof(string) && right.Type == typeof(string))
                return new StiCrystalExpression($"{right.ToOperand()}.Contains({left.Code})", typeof(bool));

            throw new StiCrystalFormulaException("The operator In needs an array or a range", node.Position);
        }

        private StiCrystalExpression TranslateInRange(StiCrystalExpression value, StiCrystalExpression range,
            StiCrystalNode node)
        {
            var parts = new List<StiCrystalExpression>();
            if (range.From != null)
                parts.Add(TranslateComparison(range.IncludeFrom ? ">=" : ">", value, range.From, node));

            if (range.To != null)
                parts.Add(TranslateComparison(range.IncludeTo ? "<=" : "<", value, range.To, node));

            return JoinConditions(parts, " && ");
        }

        /// <summary>
        /// Joins the conditions with the logical operator; one condition is returned as is.
        /// </summary>
        private static StiCrystalExpression JoinConditions(List<StiCrystalExpression> parts, string op)
        {
            if (parts.Count == 1)
                return parts[0];

            return new StiCrystalExpression(string.Join(op, parts.Select(p => p.ToOperand())), typeof(bool));
        }

        private StiCrystalExpression TranslateRange(StiCrystalNode node)
        {
            var first = TranslateNode(node.Children[0]);
            switch (node.Text)
            {
                case "upfrom":
                    return StiCrystalExpression.CreateRange(first, true, null, false);

                case "upfrom_":
                    return StiCrystalExpression.CreateRange(first, false, null, false);

                case "upto":
                    return StiCrystalExpression.CreateRange(null, false, first, true);

                case "upto_":
                    return StiCrystalExpression.CreateRange(null, false, first, false);
            }

            var second = TranslateNode(node.Children[1]);
            var includeFrom = !node.Text.StartsWith("_");
            var includeTo = !node.Text.EndsWith("_");
            return StiCrystalExpression.CreateRange(first, includeFrom, second, includeTo);
        }

        /// <summary>
        /// The subscript of a string takes a character or, with a range, a substring; the characters count from 1.
        /// </summary>
        private StiCrystalExpression TranslateIndex(StiCrystalNode node)
        {
            var split = TranslateSplitItem(node);
            if (split != null)
                return split;

            var target = TranslateNode(node.Children[0]);
            var subscript = TranslateNode(node.Children[1]);
            if (target.Type != typeof(string))
                throw new StiCrystalFormulaException("Only the subscript of a string is supported", node.Position);

            if (!subscript.IsRange)
            {
                var start = $"{Coerce(subscript, typeof(int)).ToOperand()} - 1";
                return new StiCrystalExpression($"Mid({target.Code}, {start}, 1)", typeof(string), isAtomic: true);
            }

            if (subscript.From == null || subscript.To == null || !subscript.IncludeFrom || !subscript.IncludeTo)
                throw new StiCrystalFormulaException("Only a closed range is supported in a subscript", node.Position);

            var from = Coerce(subscript.From, typeof(int)).ToOperand();
            var to = Coerce(subscript.To, typeof(int)).ToOperand();
            return new StiCrystalExpression($"Mid({target.Code}, {from} - 1, {to} - {from} + 1)", typeof(string),
                isAtomic: true);
        }

        /// <summary>
        /// Split(text, delimiter)[n] with a constant n. The interpretation has no arrays of strings, so the item is
        /// cut out by the positions of the delimiters: the position of every delimiter is searched from the previous
        /// one, and n delimiters are added to the end of the text, so a missing item is empty. The checks of the
        /// addresses, Split({checkhed.Calc_DspVendorAddr}, '~')[1..5], failed in 26 reports of the corpus.
        /// </summary>
        private StiCrystalExpression TranslateSplitItem(StiCrystalNode node)
        {
            var call = node.Children[0];
            var subscript = node.Children[1];
            if (call.Kind != StiCrystalNodeKind.Call || !string.Equals(call.Text, "split",
                StringComparison.OrdinalIgnoreCase) || call.Children.Count != 2)
                return null;

            int item;
            if (subscript.Kind != StiCrystalNodeKind.Number ||
                !int.TryParse(subscript.Text, NumberStyles.None, CultureInfo.InvariantCulture, out item) ||
                item < 1 || item > MaxSplitItem)
                return null;

            var text = TranslateNode(call.Children[0]);
            var delimiter = TranslateNode(call.Children[1]);
            if (text.Type != typeof(string) || string.IsNullOrEmpty(delimiter.Literal))
                return null;

            if (item == 1)
            {
                var first = $"{text.ToOperand()}.IndexOf({delimiter.Code})";
                var firstCode = $"({first} < 0 ? {text.Code} : Left({text.Code}, {first}))";
                return new StiCrystalExpression(firstCode, typeof(string), isAtomic: true);
            }

            var length = delimiter.Literal.Length;
            var padded = $"({text.ToOperand()} + " +
                $"{ToCSharpString(string.Concat(Enumerable.Repeat(delimiter.Literal, item)))})";
            var previous = (-length).ToString(CultureInfo.InvariantCulture);
            for (var index = 1; index < item; index++)
            {
                previous = $"{padded}.IndexOf({delimiter.Code}, {previous} + {length})";
            }

            var start = $"{previous} + {length}";
            var next = $"{padded}.IndexOf({delimiter.Code}, {start})";
            var code = $"{padded}.Substring({start}, {next} - ({start}))";
            return new StiCrystalExpression(code, typeof(string), isAtomic: true);
        }

        /// <summary>
        /// Count(Split(text, delimiter)) and UBound of it. The arguments of a call are translated first, and a bare
        /// Split has no type of an array to return, so the formula failed before Count was reached. The number of
        /// the items is the number of the delimiters plus one: the text without the delimiters is shorter by their
        /// total length; an empty text has no items in Crystal. A check of an address before taking its part, if Count(Split(url, "/")) >= 1, left the
        /// group of a subreport without its formula.
        /// </summary>
        private StiCrystalExpression TranslateSplitCount(string lowerName, List<StiCrystalNode> argumentNodes)
        {
            if (lowerName != "count" && lowerName != "ubound" || argumentNodes.Count != 1)
                return null;

            var call = argumentNodes[0];
            if (call.Kind != StiCrystalNodeKind.Call || !string.Equals(call.Text, "split",
                StringComparison.OrdinalIgnoreCase) || call.Children.Count != 2)
                return null;

            var text = TranslateNode(call.Children[0]);
            var delimiter = TranslateNode(call.Children[1]);
            if (text.Type != typeof(string) || string.IsNullOrEmpty(delimiter.Literal))
                return null;

            var operand = text.ToOperand();
            var removed = $"{operand}.Length - {operand}.Replace({delimiter.Code}, \"\").Length";
            var length = delimiter.Literal.Length;
            var count = length == 1
                ? $"{removed} + 1"
                : $"({removed}) / {length.ToString(CultureInfo.InvariantCulture)} + 1";
            var code = $"({operand}.Length == 0 ? 0 : {count})";

            return new StiCrystalExpression(code, typeof(int), isAtomic: true);
        }

        /// <summary>
        /// Adds and subtracts numbers, concatenates strings, adds days to a date and subtracts dates.
        /// The difference of two dates is the number of days.
        /// </summary>
        private StiCrystalExpression TranslateAdditive(string op, StiCrystalExpression left, StiCrystalExpression right,
            StiCrystalNode node)
        {
            if (op == "+" && left.Type == typeof(string) && right.Type == typeof(string))
                return new StiCrystalExpression($"{left.ToOperand()} + {right.ToOperand()}", typeof(string));

            if (IsDate(left.Type) && IsNumber(right.Type))
            {
                var number = Coerce(right, typeof(double));
                var days = op == "+" ? number.Code : "-" + number.ToOperand();
                return new StiCrystalExpression($"{left.ToOperand()}.AddDays({days})", typeof(DateTime), isAtomic: true);
            }

            if (op == "+" && IsNumber(left.Type) && IsDate(right.Type))
            {
                var code = $"{right.ToOperand()}.AddDays({Coerce(left, typeof(double)).Code})";
                return new StiCrystalExpression(code, typeof(DateTime), isAtomic: true);
            }

            if (op == "-" && IsDate(left.Type) && IsDate(right.Type))
                return new StiCrystalExpression($"({left.ToOperand()} - {right.ToOperand()}).TotalDays", typeof(double),
                    isAtomic: true);

            return TranslateArithmetic(op, left, right, node);
        }

        private static StiCrystalExpression TranslateArithmetic(string op, StiCrystalExpression left,
            StiCrystalExpression right, StiCrystalNode node)
        {
            RequireNumber(left, node);
            RequireNumber(right, node);

            var type = GetCommonNumberType(left.Type, right.Type);
            return new StiCrystalExpression($"{Coerce(left, type).ToOperand()} {op} {Coerce(right, type).ToOperand()}",
                type)
            {
                IsCurrency = type == typeof(decimal) ? IsCurrency(left) || IsCurrency(right) : (bool?)null
            };
        }

        /// <summary>
        /// True for a currency of Crystal: a decimal which is not known to be a number.
        /// </summary>
        private static bool IsCurrency(StiCrystalExpression value)
        {
            return value.Type == typeof(decimal) && value.IsCurrency != false;
        }

        /// <summary>
        /// The division in Crystal is never an integer one, so integer operands are converted to double.
        /// </summary>
        private static StiCrystalExpression TranslateDivision(StiCrystalExpression left, StiCrystalExpression right,
            StiCrystalNode node)
        {
            RequireNumber(left, node);
            RequireNumber(right, node);

            // A currency divided by a currency is a number in Crystal, a percent is printed without the currency
            var type = GetCommonNumberType(left.Type, right.Type);
            if (type == typeof(decimal))
                return new StiCrystalExpression($"{Coerce(left, type).ToOperand()} / {Coerce(right, type).ToOperand()}",
                    type)
                {
                    IsCurrency = IsCurrency(left) && !IsCurrency(right)
                };

            var dividend = left.Type == typeof(double) ? left.ToOperand() : "(double)" + left.ToOperand();
            return new StiCrystalExpression($"{dividend} / {right.ToOperand()}", typeof(double));
        }

        /// <summary>
        /// If without Else gives the default value of the type of the branch Then, as in Crystal.
        /// </summary>
        private StiCrystalExpression TranslateIf(StiCrystalNode node)
        {
            var condition = ToCondition(TranslateNode(node.Children[0]));
            RequireBoolean(condition, node);

            var count = assignmentCount;
            var thenValue = TranslateStatement(node.Children[1]);
            var elseValue = node.Children.Count > 2 ? TranslateStatement(node.Children[2]) : null;
            if (thenValue == null)
                throw new StiCrystalFormulaException("The branch Then has no value", node.Position);

            if (elseValue == null)
                elseValue = GetDefaultValue(thenValue.Type);

            return CreateConditional(condition, thenValue, elseValue, node, assignmentCount > count);
        }

        /// <summary>
        /// The ternary operator; the branches may assign global variables, both modes evaluate only one of them.
        /// </summary>
        private StiCrystalExpression CreateConditional(StiCrystalExpression condition, StiCrystalExpression thenValue,
            StiCrystalExpression elseValue, StiCrystalNode node, bool hasAssignments = false)
        {
            var type = GetCommonType(thenValue, elseValue, node);

            // The parser of the interpretation mode gives the ternary operator the type object, which the logical
            // operators don't accept, so a boolean choice is written with the logical operators only; with the
            // assignments in the branches they would assign in both, so the ternary operator is cast
            if (type == typeof(bool) && hasAssignments)
            {
                return new StiCrystalExpression($"(bool)({condition.ToOperand()} ? {thenValue.ToOperand()} : " +
                    $"{elseValue.ToOperand()})", type);
            }

            if (type == typeof(bool))
                return CreateLogicalChoice(condition, thenValue, elseValue);

            var thenCoerced = Coerce(thenValue, type);
            var elseCoerced = Coerce(elseValue, type);
            var code = $"{condition.ToOperand()} ? {thenCoerced.ToOperand()} : " + elseCoerced.ToOperand();
            return new StiCrystalExpression(code, type)
            {
                HasWidePower = thenCoerced.HasWidePower || elseCoerced.HasWidePower,
                IsCurrency = type == typeof(decimal) ? IsCurrency(thenCoerced) || IsCurrency(elseCoerced) : (bool?)null
            };
        }

        /// <summary>
        /// The boolean choice with the logical operators; the constant branches are folded, so the conditions of
        /// formatting, whose branches are true or false, stay readable.
        /// </summary>
        private static StiCrystalExpression CreateLogicalChoice(StiCrystalExpression condition,
            StiCrystalExpression thenValue, StiCrystalExpression elseValue)
        {
            var thenCode = thenValue.Code;
            var elseCode = elseValue.Code;
            if ((thenCode == "true" || thenCode == "false") && thenCode == elseCode)
                return thenValue;

            if (thenCode == "true" && elseCode == "false")
                return condition;

            if (thenCode == "false" && elseCode == "true")
                return new StiCrystalExpression("!" + condition.ToOperand(), typeof(bool));

            if (thenCode == "true")
                return new StiCrystalExpression($"{condition.ToOperand()} || {elseValue.ToOperand()}", typeof(bool));

            if (thenCode == "false")
                return new StiCrystalExpression($"!{condition.ToOperand()} && {elseValue.ToOperand()}", typeof(bool));

            if (elseCode == "true")
                return new StiCrystalExpression($"!{condition.ToOperand()} || {thenValue.ToOperand()}", typeof(bool));

            if (elseCode == "false")
                return new StiCrystalExpression($"{condition.ToOperand()} && {thenValue.ToOperand()}", typeof(bool));

            var logical = $"{condition.ToOperand()} && {thenValue.ToOperand()} || " +
                $"!{condition.ToOperand()} && {elseValue.ToOperand()}";
            return new StiCrystalExpression(logical, typeof(bool));
        }

        /// <summary>
        /// Select becomes a chain of the ternary operators; a case may list several values and ranges.
        /// </summary>
        private StiCrystalExpression TranslateSelect(StiCrystalNode node)
        {
            var subject = TranslateNode(node.Children[0]);
            var cases = node.Children.Skip(1).ToList();

            var count = assignmentCount;
            StiCrystalExpression result = null;
            var defaultCase = cases.FirstOrDefault(c => c.Text == "default");
            if (defaultCase != null)
                result = TranslateStatement(defaultCase.Children[0]);

            var branches = cases.Where(c => c.Text != "default").Reverse().ToList();
            if (result == null)
            {
                var firstValue = branches.Count > 0 ? TranslateStatement(branches.Last().Children.Last()) : null;
                if (firstValue == null)
                    throw new StiCrystalFormulaException("Select without cases", node.Position);

                result = GetDefaultValue(firstValue.Type);
            }

            foreach (var branch in branches)
            {
                var values = branch.Children.Take(branch.Children.Count - 1).Select(TranslateNode).ToList();
                var condition = TranslateIn(subject, StiCrystalExpression.CreateArray(values), node);
                var value = TranslateStatement(branch.Children.Last());
                result = CreateConditional(condition, value, result, node, assignmentCount > count);
            }

            return result;
        }

        private static Type GetVariableType(string variableType)
        {
            switch (variableType)
            {
                case "numbervar":
                    return typeof(double);

                case "currencyvar":
                    return typeof(decimal);

                case "booleanvar":
                    return typeof(bool);

                case "datevar":
                case "datetimevar":
                case "timevar":
                    return typeof(DateTime);

                default:
                    return typeof(string);
            }
        }

        /// <summary>
        /// The value of an empty Else branch or of a declared variable without a value.
        /// </summary>
        private static StiCrystalExpression GetDefaultValue(Type type)
        {
            if (type == typeof(string))
                return new StiCrystalExpression("\"\"", type, isAtomic: true);

            if (type == typeof(bool))
                return new StiCrystalExpression("false", type, isAtomic: true);

            if (IsDate(type))
                return new StiCrystalExpression("DateSerial(1, 1, 1)", typeof(DateTime), isAtomic: true);

            if (IsNumber(type))
                return Coerce(new StiCrystalExpression("0", typeof(int), isAtomic: true), type);

            throw new StiCrystalFormulaException($"No default value of the type {type.Name}");
        }

        private static Type GetCommonType(StiCrystalExpression first, StiCrystalExpression second, StiCrystalNode node)
        {
            if (first.Type == second.Type)
                return first.Type;

            if (IsNumber(first.Type) && IsNumber(second.Type))
                return first.HasWidePower || second.HasWidePower
                    ? typeof(double)
                    : GetCommonNumberType(first.Type, second.Type);

            if (IsDate(first.Type) && IsDate(second.Type))
                return typeof(DateTime);

            if (first.Type == typeof(object))
                return second.Type;

            if (second.Type == typeof(object))
                return first.Type;

            throw new StiCrystalFormulaException(
                $"The branches have different types {first.Type.Name} and {second.Type.Name}",
                node.Position);
        }

        private static Type GetCommonNumberType(Type first, Type second)
        {
            if (first == typeof(decimal) || second == typeof(decimal))
                return typeof(decimal);

            if (!IsInteger(first) || !IsInteger(second))
                return typeof(double);

            if (first == typeof(long) || second == typeof(long))
                return typeof(long);

            return typeof(int);
        }

        /// <summary>
        /// Converts a number to the specified numeric type with a cast; other values are returned as is.
        /// </summary>
        private static StiCrystalExpression Coerce(StiCrystalExpression value, Type type)
        {
            if (value.Type == type || !IsNumber(type) || !IsNumber(value.Type) && value.Type != typeof(object))
                return value;

            if (type == typeof(double) && value.Type != typeof(decimal) && value.Type != typeof(object))
                return value;

            if (type == typeof(long) && IsInteger(value.Type) && value.Type != typeof(ulong))
                return value;

            // A number made decimal stays a number, a value of an unknown type may be a currency
            return new StiCrystalExpression($"({GetTypeName(type)}){value.ToOperand()}", type)
            {
                IsCurrency = value.Type == typeof(object) ? (bool?)null : false
            };
        }

        private static string GetTypeName(Type type)
        {
            if (type == typeof(int))
                return "int";

            if (type == typeof(long))
                return "long";

            if (type == typeof(double))
                return "double";

            if (type == typeof(decimal))
                return "decimal";

            if (type == typeof(string))
                return "string";

            if (type == typeof(bool))
                return "bool";

            return type.Name;
        }

        private static bool IsNumber(Type type)
        {
            return type == typeof(int) || type == typeof(long) || type == typeof(double) || type == typeof(decimal) ||
                type == typeof(short) || type == typeof(byte) || type == typeof(float) || type == typeof(uint) ||
                type == typeof(ulong) || type == typeof(ushort) || type == typeof(sbyte);
        }

        private static bool IsInteger(Type type)
        {
            return type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte) ||
                type == typeof(uint) || type == typeof(ulong) || type == typeof(ushort) || type == typeof(sbyte);
        }

        private static bool IsDate(Type type)
        {
            return type == typeof(DateTime);
        }

        private static void RequireNumber(StiCrystalExpression value, StiCrystalNode node)
        {
            if (!IsNumber(value.Type) && value.Type != typeof(object))
                throw new StiCrystalFormulaException($"A number expected instead of {value.Type.Name}", node.Position);
        }

        private static void RequireString(StiCrystalExpression value, StiCrystalNode node)
        {
            if (value.Type != typeof(string) && value.Type != typeof(object))
                throw new StiCrystalFormulaException($"A string expected instead of {value.Type.Name}", node.Position);
        }

        /// <summary>
        /// A formatting formula without a known checkbox uses false in a boolean context (G2397, G2398,
        /// G2400). A suppression formula already has the boolean value of its own checkbox.
        /// </summary>
        private static StiCrystalExpression ToCondition(StiCrystalExpression value)
        {
            var defaultAttribute = StiCrystalFormatConstants.DefaultAttribute.ToString(CultureInfo.InvariantCulture);
            return value.Type == typeof(int) && value.Code == defaultAttribute
                ? new StiCrystalExpression("false", typeof(bool), isAtomic: true)
                : value;
        }

        private static void RequireBoolean(StiCrystalExpression value, StiCrystalNode node)
        {
            if (value.Type != typeof(bool) && value.Type != typeof(object))
                throw new StiCrystalFormulaException($"A boolean expected instead of {value.Type.Name}", node.Position);
        }

        private static string ToCSharpString(string text)
        {
            var sb = new StringBuilder("\"");
            foreach (var ch in text)
            {
                switch (ch)
                {
                    case '"':
                        sb.Append("\\\"");
                        break;

                    case '\\':
                        sb.Append("\\\\");
                        break;

                    case '\r':
                        sb.Append("\\r");
                        break;

                    case '\n':
                        sb.Append("\\n");
                        break;

                    case '\t':
                        sb.Append("\\t");
                        break;

                    default:
                        if (char.IsControl(ch))
                            sb.Append($"\\u{(int)ch:X4}");

                        else
                            sb.Append(ch);

                        break;
                }
            }

            return sb.Append('"').ToString();
        }
        #endregion

        public StiCrystalTranslator(IStiCrystalResolver resolver)
        {
            this.resolver = resolver;
        }
    }
}
