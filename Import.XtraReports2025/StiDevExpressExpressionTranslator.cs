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
using System.Text;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// Translates an expression of the criteria language of DevExpress ("Iif([Price] > 10, 'a', 'b')") into
    /// an expression of Stimulsoft. A field is resolved by the caller: only it knows the data sources.
    /// </summary>
    internal class StiDevExpressExpressionTranslator
    {
        #region Fields
        private string text;
        private Func<string, string> resolveField;
        private Func<string, string> resolveCollection;
        // the references to the variables which are lists of values
        private ICollection<string> listReferences;
        private int collectionDepth;
        private HashSet<string> fieldReferences = new HashSet<string>();
        private int position;
        #endregion

        #region Methods
        /// <summary>
        /// Returns the expression of Stimulsoft, or null and the reason when the expression can't be translated.
        /// </summary>
        public static string Translate(string expression, Func<string, string> resolveField,
            Func<string, string> resolveCollection, ICollection<string> listReferences, out string error)
        {
            var translator = new StiDevExpressExpressionTranslator(expression, resolveField, resolveCollection);
            translator.listReferences = listReferences;

            try
            {
                var result = translator.ParseOr();
                translator.SkipSpaces();

                if (translator.position < translator.text.Length)
                    throw translator.Fail($"unexpected '{translator.text[translator.position]}'");

                error = null;
                return Unwrap(result);
            }
            catch (FormatException e)
            {
                error = e.Message;
                return null;
            }
        }

        private FormatException Fail(string message)
        {
            return new FormatException($"{message} at {position}");
        }

        private void SkipSpaces()
        {
            while (position < text.Length)
            {
                if (char.IsWhiteSpace(text[position]))
                {
                    position++;
                }
                else if (text[position] == '/' && position + 1 < text.Length && text[position + 1] == '*')
                {
                    var end = text.IndexOf("*/", position + 2, StringComparison.Ordinal);
                    position = end < 0 ? text.Length : end + 2;
                }
                else
                {
                    break;
                }
            }
        }

        private static bool IsNameChar(char symbol)
        {
            return char.IsLetterOrDigit(symbol) || symbol == '_';
        }

        private static bool IsName(string value)
        {
            if (string.IsNullOrEmpty(value) || char.IsDigit(value[0]))
                return false;

            foreach (var symbol in value)
            {
                if (!IsNameChar(symbol))
                    return false;
            }
            return true;
        }

        private bool TryKeyword(string word)
        {
            SkipSpaces();

            if (string.Compare(text, position, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) != 0)
                return false;

            var end = position + word.Length;
            if (end < text.Length && IsNameChar(text[end]))
                return false;

            position = end;
            return true;
        }

        private bool TryOperator(string symbol)
        {
            SkipSpaces();

            if (string.CompareOrdinal(text, position, symbol, 0, symbol.Length) != 0)
                return false;

            position += symbol.Length;
            return true;
        }

        private bool IsNext(char symbol)
        {
            SkipSpaces();
            return position < text.Length && text[position] == symbol;
        }

        private void Expect(char symbol)
        {
            SkipSpaces();

            if (position >= text.Length || text[position] != symbol)
                throw Fail($"'{symbol}' is expected");

            position++;
        }

        // The text is one expression in parentheses: "(a + b)", but not "(a) + (b)".
        private static bool IsWrapped(string value)
        {
            if (value.Length < 2 || value[0] != '(' || value[value.Length - 1] != ')')
                return false;

            var depth = 0;
            var inString = false;

            for (var index = 0; index < value.Length; index++)
            {
                var symbol = value[index];

                if (inString)
                {
                    if (symbol == '\\')
                        index++;

                    else if (symbol == '"')
                        inString = false;

                    continue;
                }

                if (symbol == '"')
                    inString = true;

                else if (symbol == '(')
                    depth++;

                else if (symbol == ')' && --depth == 0 && index < value.Length - 1)
                    return false;
            }
            return true;
        }

        private static string Wrap(string value)
        {
            return IsWrapped(value) ? value : $"({value})";
        }

        private static string Unwrap(string value)
        {
            return IsWrapped(value) ? value.Substring(1, value.Length - 2) : value;
        }

        private string ParseOr()
        {
            var left = ParseAnd();

            while (TryOperator("||") || TryKeyword("Or"))
            {
                left = $"({left} || {ParseAnd()})";
            }
            return left;
        }

        private string ParseAnd()
        {
            var left = ParseNot();

            while (TryOperator("&&") || TryKeyword("And"))
            {
                left = $"({left} && {ParseNot()})";
            }
            return left;
        }

        private string ParseNot()
        {
            SkipSpaces();
            var isNot = position < text.Length && text[position] == '!'
                && (position + 1 >= text.Length || text[position + 1] != '=');

            if (isNot)
                position++;

            else
                isNot = TryKeyword("Not");

            return isNot ? $"!{Wrap(ParseNot())}" : ParseComparison();
        }

        // A field of a data source can be null only for the function of the report: the value itself comes
        // to the expression already converted.
        private string GetNullCheck(string operand, bool isNot)
        {
            var value = Unwrap(operand);
            var dot = value.IndexOf('.');
            var check = $"({value} == null)";

            if (fieldReferences.Contains(value) && dot > 0 && IsName(value.Substring(0, dot))
                && IsName(value.Substring(dot + 1)))
            {
                check = $"IsNull({value.Substring(0, dot)}, \"{value.Substring(dot + 1)}\")";
            }
            return isNot ? $"!{check}" : check;
        }

        private string ParseComparison()
        {
            var left = ParseAdditive();

            while (true)
            {
                if (TryKeyword("Is"))
                {
                    var isNot = TryKeyword("Not");
                    if (!TryKeyword("Null"))
                        throw Fail("'Null' is expected");

                    left = GetNullCheck(left, isNot);
                    continue;
                }

                var start = position;
                var negate = TryKeyword("Not");

                if (TryKeyword("In"))
                {
                    var items = new List<string>();
                    var values = ParseArguments();

                    foreach (var value in values)
                    {
                        items.Add($"{left} == {value}");
                    }

                    if (items.Count == 0)
                        throw Fail("the list of 'In' is empty");

                    // "[Field] In (?parameter)" with a parameter of many values
                    left = values.Count == 1 && IsList(values[0])
                        ? $"{values[0]}.Contains({left})"
                        : $"({string.Join(" || ", items)})";
                    if (negate)
                        left = $"!{left}";

                    continue;
                }

                if (TryKeyword("Between"))
                {
                    var bounds = ParseArguments();
                    if (bounds.Count != 2)
                        throw Fail("'Between' needs two values");

                    left = $"({left} >= {bounds[0]} && {left} <= {bounds[1]})";
                    if (negate)
                        left = $"!{left}";

                    continue;
                }

                if (TryKeyword("Like"))
                    throw Fail("'Like' is not supported");

                if (negate)
                {
                    position = start;
                    break;
                }

                string operation = null;

                if (TryOperator("=="))
                    operation = "==";

                else if (TryOperator("!=") || TryOperator("<>"))
                    operation = "!=";

                else if (TryOperator("<="))
                    operation = "<=";

                else if (TryOperator(">="))
                    operation = ">=";

                else if (TryOperator("="))
                    operation = "==";

                else if (TryOperator("<"))
                    operation = "<";

                else if (TryOperator(">"))
                    operation = ">";

                if (operation == null)
                    break;

                var right = ParseAdditive();

                if (right == "null" && (operation == "==" || operation == "!="))
                    left = GetNullCheck(left, operation == "!=");

                else
                    left = $"({left} {operation} {right})";
            }
            return left;
        }

        private string ParseAdditive()
        {
            var left = ParseMultiplicative();

            while (true)
            {
                SkipSpaces();
                if (position >= text.Length || (text[position] != '+' && text[position] != '-'))
                    break;

                var operation = text[position];
                position++;
                left = $"({left} {operation} {ParseMultiplicative()})";
            }
            return left;
        }

        private string ParseMultiplicative()
        {
            var left = ParseUnary();

            while (true)
            {
                SkipSpaces();
                if (position >= text.Length || (text[position] != '*' && text[position] != '/' && text[position] != '%'))
                    break;

                var operation = text[position];
                position++;
                left = $"({left} {operation} {ParseUnary()})";
            }
            return left;
        }

        private string ParseUnary()
        {
            SkipSpaces();

            if (position < text.Length && text[position] == '-')
            {
                position++;
                return $"-{ParseUnary()}";
            }

            if (position < text.Length && text[position] == '+')
            {
                position++;
                return ParseUnary();
            }
            return ParsePrimary();
        }

        private static string ToStringLiteral(string value)
        {
            var builder = new StringBuilder("\"");

            foreach (var symbol in value)
            {
                switch (symbol)
                {
                    case '\\':
                        builder.Append("\\\\");
                        break;

                    case '"':
                        builder.Append("\\\"");
                        break;

                    case '\r':
                        builder.Append("\\r");
                        break;

                    case '\n':
                        builder.Append("\\n");
                        break;

                    case '\t':
                        builder.Append("\\t");
                        break;

                    default:
                        builder.Append(symbol);
                        break;
                }
            }
            return builder.Append('"').ToString();
        }

        private string ParseString()
        {
            var builder = new StringBuilder();
            position++;

            while (true)
            {
                if (position >= text.Length)
                    throw Fail("the string is not closed");

                var symbol = text[position++];
                if (symbol != '\'')
                {
                    builder.Append(symbol);
                    continue;
                }

                // a doubled quote is a quote inside of the string
                if (position < text.Length && text[position] == '\'')
                {
                    builder.Append('\'');
                    position++;
                    continue;
                }
                break;
            }
            return ToStringLiteral(builder.ToString());
        }

        private string ParseNumber()
        {
            var start = position;

            while (position < text.Length && (char.IsDigit(text[position]) || text[position] == '.'))
            {
                position++;
            }

            var number = text.Substring(start, position - start);
            if (position >= text.Length || !char.IsLetter(text[position]))
                return number;

            var suffix = char.ToLowerInvariant(text[position]);
            position++;

            return suffix == 'm' ? number + "m" : number;
        }

        private string ReadBrackets()
        {
            var end = text.IndexOf(']', position);
            if (end < 0)
                throw Fail("']' is expected");

            var name = text.Substring(position + 1, end - position - 1).Trim();
            position = end + 1;
            return name;
        }

        private bool IsList(string reference)
        {
            return listReferences != null && listReferences.Contains(reference);
        }

        private string ResolveField(string path)
        {
            if (path.Length == 0)
                throw Fail("the name of the field is empty");

            // inside of an aggregate the row of the report is not the row which is counted
            if (collectionDepth > 0 && path.StartsWith("^", StringComparison.Ordinal))
                throw Fail($"the field [{path}] of the outer row in an aggregate is not supported");

            var reference = resolveField(path);
            if (reference == null)
                throw Fail($"the field [{path}] is not found");

            fieldReferences.Add(reference);
            return reference;
        }

        // An aggregate of the rows of a data source: "[].Sum([Price])", "[][[Kind] == 'A'].Count()".
        // The report counts it as a total of the whole source, the filter goes into the value.
        private string ParseCollection(string path)
        {
            var source = resolveCollection(path);
            if (source == null)
                throw Fail($"an aggregate of the collection [{path}] is not supported");

            collectionDepth++;
            string filter = null;

            if (IsNext('['))
            {
                position++;
                if (!IsNext(']'))
                    filter = Unwrap(ParseOr());

                Expect(']');
            }

            Expect('.');
            var name = ReadName();
            var arguments = ParseArguments();
            collectionDepth--;

            var function = name.ToLowerInvariant();
            var value = arguments.Count == 1 ? arguments[0] : null;

            if (function == "count" && arguments.Count == 0)
                return filter == null ? $"Totals.Count({source})" : $"Totals.Sum({source}, IIF({filter}, 1, 0))";

            if (function == "sum" && value != null)
                return $"Totals.Sum({source}, {(filter == null ? value : $"IIF({filter}, {value}, 0)")})";

            if (filter == null && value != null && (function == "avg" || function == "min" || function == "max"))
                return $"Totals.{char.ToUpperInvariant(function[0])}{function.Substring(1)}({source}, {value})";

            throw Fail($"the aggregate '{name}' of the collection [{path}] is not supported");
        }

        private string ParseField()
        {
            var path = ReadBrackets();

            // "[Order].[Total]" is the same as "[Order.Total]"
            while (true)
            {
                var start = position;
                if (TryOperator(".") && IsNext('['))
                {
                    path += "." + ReadBrackets();
                    continue;
                }

                position = start;
                break;
            }

            if (IsNext('.') || IsNext('['))
                return ParseCollection(path);

            return ResolveField(path);
        }

        private string ReadName()
        {
            var start = position;

            while (position < text.Length && IsNameChar(text[position]))
            {
                position++;
            }
            return text.Substring(start, position - start);
        }

        private List<string> ParseArguments()
        {
            var arguments = new List<string>();
            Expect('(');

            if (IsNext(')'))
            {
                position++;
                return arguments;
            }

            while (true)
            {
                arguments.Add(Unwrap(ParseOr()));

                if (IsNext(','))
                {
                    position++;
                    continue;
                }

                Expect(')');
                return arguments;
            }
        }

        private string ParsePrimary()
        {
            SkipSpaces();
            if (position >= text.Length)
                throw Fail("the expression is not finished");

            var symbol = text[position];

            if (symbol == '(')
            {
                position++;
                var inner = ParseOr();
                Expect(')');
                return Wrap(inner);
            }

            if (symbol == '\'')
                return ParseString();

            if (symbol == '[')
                return ParseField();

            var isNumber = char.IsDigit(symbol)
                || (symbol == '.' && position + 1 < text.Length && char.IsDigit(text[position + 1]));

            if (isNumber)
                return ParseNumber();

            if (symbol == '?')
            {
                position++;
                var parameter = ReadName();
                return parameter.Length == 0 ? "null" : ResolveField("Parameters." + parameter);
            }

            if (!char.IsLetter(symbol) && symbol != '_')
                throw Fail($"unexpected '{symbol}'");

            var name = ReadName();
            if (IsNext('('))
                return TranslateFunction(name, ParseArguments());

            switch (name.ToLowerInvariant())
            {
                case "true":
                    return "true";

                case "false":
                    return "false";

                case "null":
                    return "null";

                default:
                    return ResolveField(name);
            }
        }

        private FormatException FailArguments(string name)
        {
            return Fail($"the function '{name}' has an unexpected count of arguments");
        }

        private static string ToText(string value)
        {
            return value.StartsWith("\"", StringComparison.Ordinal) && value.IndexOf('"', 1) == value.Length - 1
                ? value
                : $"ToString({value})";
        }

        // The char of a code which is written as a number: Char(13).
        private static string GetCharLiteral(string argument)
        {
            int code;
            if (!int.TryParse(argument, NumberStyles.Integer, CultureInfo.InvariantCulture, out code)
                || code < 0 || code > char.MaxValue)
                return null;

            return ToStringLiteral(((char)code).ToString());
        }

        private string TranslateFunction(string name, List<string> a)
        {
            var count = a.Count;

            switch (name.ToLowerInvariant())
            {
                case "iif":
                    if (count < 3 || count % 2 == 0)
                        throw FailArguments(name);

                    var result = a[count - 1];
                    for (var index = count - 3; index >= 0; index -= 2)
                    {
                        result = $"IIF({a[index]}, {a[index + 1]}, {result})";
                    }
                    return result;

                case "isnull":
                    if (count == 1)
                        return GetNullCheck(a[0], isNot: false);

                    if (count == 2)
                        return $"IIF({GetNullCheck(a[0], isNot: false)}, {a[1]}, {a[0]})";

                    throw FailArguments(name);

                case "isnullorempty":
                    if (count != 1)
                        throw FailArguments(name);

                    return $"({GetNullCheck(a[0], isNot: false)} || {ToText(a[0])}.Length == 0)";

                case "trim":
                    return Call(name, "Trim", a, 1);

                case "len":
                    return Call(name, "Length", a, 1);

                case "upper":
                    return Call(name, "ToUpperCase", a, 1);

                case "lower":
                    return Call(name, "ToLowerCase", a, 1);

                case "replace":
                    return Call(name, "Replace", a, 3);

                case "substring":
                    if (count == 3)
                        return $"Substring({a[0]}, {a[1]}, {a[2]})";

                    if (count == 2)
                        return $"{ToText(a[0])}.Substring({a[1]})";

                    throw FailArguments(name);

                case "join":
                    // the values of a parameter in one string: "1,2,3"; one value is the string of itself
                    if (count != 1)
                        throw FailArguments(name);

                    return IsList(a[0]) ? $"{a[0]}.ToQueryString()" : $"ToString({a[0]})";

                case "concat":
                    if (count == 0)
                        throw FailArguments(name);

                    var parts = new List<string>();
                    foreach (var argument in a)
                    {
                        parts.Add(ToText(argument));
                    }
                    return $"({string.Join(" + ", parts)})";

                case "contains":
                case "startswith":
                case "endswith":
                    if (count != 2)
                        throw FailArguments(name);

                    var method = name.ToLowerInvariant() == "contains" ? "Contains"
                        : name.ToLowerInvariant() == "startswith" ? "StartsWith" : "EndsWith";
                    return $"{ToText(a[0])}.{method}({a[1]})";

                case "charindex":
                    if (count != 2)
                        throw FailArguments(name);

                    return $"{ToText(a[1])}.IndexOf({a[0]})";

                case "padleft":
                case "padright":
                    if (count != 2 && count != 3)
                        throw FailArguments(name);

                    var pad = name.ToLowerInvariant() == "padleft" ? "PadLeft" : "PadRight";
                    return $"{ToText(a[0])}.{pad}({a[1]})";

                case "tostr":
                    return Call(name, "ToString", a, 1);

                case "newline":
                    if (count != 0)
                        throw FailArguments(name);

                    return "\"\\n\"";

                case "char":
                    if (count != 1 || GetCharLiteral(a[0]) == null)
                        throw FailArguments(name);

                    return GetCharLiteral(a[0]);

                case "formatstring":
                    if (count < 2)
                        throw FailArguments(name);

                    return $"Format({string.Join(", ", a)})";

                case "toint":
                    return Call(name, "System.Convert.ToInt32", a, 1);

                case "tolong":
                    return Call(name, "System.Convert.ToInt64", a, 1);

                case "tofloat":
                case "todouble":
                    return Call(name, "System.Convert.ToDouble", a, 1);

                case "todecimal":
                    return Call(name, "System.Convert.ToDecimal", a, 1);

                case "abs":
                    return Call(name, "Abs", a, 1);

                case "sign":
                    return Call(name, "Sign", a, 1);

                case "floor":
                    return Call(name, "Floor", a, 1);

                case "ceiling":
                    return Call(name, "Ceiling", a, 1);

                case "sqr":
                    return Call(name, "Sqrt", a, 1);

                case "round":
                    if (count != 1 && count != 2)
                        throw FailArguments(name);

                    return $"Round({string.Join(", ", a)})";

                case "now":
                case "localdatetimenow":
                    return Constant(name, "DateTime.Now", a);

                case "utcnow":
                    return Constant(name, "DateTime.UtcNow", a);

                case "today":
                case "localdatetimetoday":
                    return Constant(name, "DateTime.Today", a);

                case "localdatetimeyesterday":
                    return Constant(name, "AddDays(DateTime.Today, -1)", a);

                case "localdatetimetomorrow":
                    return Constant(name, "AddDays(DateTime.Today, 1)", a);

                case "localdatetimethisyear":
                    return Constant(name, "DateSerial(Year(DateTime.Today), 1, 1)", a);

                case "localdatetimelastyear":
                    return Constant(name, "DateSerial(Year(DateTime.Today) - 1, 1, 1)", a);

                case "localdatetimenextyear":
                    return Constant(name, "DateSerial(Year(DateTime.Today) + 1, 1, 1)", a);

                case "localdatetimethismonth":
                    return Constant(name, "DateSerial(Year(DateTime.Today), Month(DateTime.Today), 1)", a);

                case "localdatetimelastmonth":
                    return Constant(name,
                        "AddMonths(DateSerial(Year(DateTime.Today), Month(DateTime.Today), 1), -1)", a);

                case "localdatetimenextmonth":
                    return Constant(name,
                        "AddMonths(DateSerial(Year(DateTime.Today), Month(DateTime.Today), 1), 1)", a);

                case "getdate":
                    if (count != 1)
                        throw FailArguments(name);

                    return $"DateSerial(Year({a[0]}), Month({a[0]}), Day({a[0]}))";

                case "getyear":
                    return Call(name, "Year", a, 1);

                case "getmonth":
                    return Call(name, "Month", a, 1);

                case "getday":
                    return Call(name, "Day", a, 1);

                case "gethour":
                    return Call(name, "Hour", a, 1);

                case "getminute":
                    return Call(name, "Minute", a, 1);

                case "getsecond":
                    return Call(name, "Second", a, 1);

                case "getdayofyear":
                    return Call(name, "DayOfYear", a, 1);

                case "addyears":
                    return Call(name, "AddYears", a, 2);

                case "addmonths":
                    return Call(name, "AddMonths", a, 2);

                case "adddays":
                    return Call(name, "AddDays", a, 2);

                case "addhours":
                    return Call(name, "AddHours", a, 2);

                case "addminutes":
                    return Call(name, "AddMinutes", a, 2);

                case "addseconds":
                    return Call(name, "AddSeconds", a, 2);

                case "datediffday":
                    if (count != 2)
                        throw FailArguments(name);

                    return $"DateDiff({a[1]}, {a[0]}).Days";

                case "datediffyear":
                    if (count != 2)
                        throw FailArguments(name);

                    return $"(Year({a[1]}) - Year({a[0]}))";

                case "datediffmonth":
                    if (count != 2)
                        throw FailArguments(name);

                    return $"((Year({a[1]}) - Year({a[0]})) * 12 + Month({a[1]}) - Month({a[0]}))";

                case "sumsum":
                case "sum":
                    return Call(name, "Sum", a, 1);

                case "sumavg":
                case "avg":
                    return Call(name, "Avg", a, 1);

                case "sumrunningsum":
                    return Call(name, "SumRunning", a, 1);

                case "sumdsum":
                    return Call(name, "SumDistinct", a, 1);

                case "sumdcount":
                    return Call(name, "CountDistinct", a, 1);

                case "summedian":
                    return Call(name, "Median", a, 1);

                case "sumcount":
                case "count":
                    if (count > 1)
                        throw FailArguments(name);

                    return "Count()";

                case "sumrecordnumber":
                    if (count > 1)
                        throw FailArguments(name);

                    return "Line";

                case "summin":
                    return Call(name, "Min", a, 1);

                case "summax":
                    return Call(name, "Max", a, 1);

                case "min":
                    if (count == 1)
                        return $"Min({a[0]})";

                    return Call(name, "Minimum", a, 2);

                case "max":
                    if (count == 1)
                        return $"Max({a[0]})";

                    return Call(name, "Maximum", a, 2);

                default:
                    throw Fail($"the function '{name}' is not supported");
            }
        }

        private string Call(string name, string function, List<string> arguments, int count)
        {
            if (arguments.Count != count)
                throw FailArguments(name);

            return $"{function}({string.Join(", ", arguments)})";
        }

        private string Constant(string name, string value, List<string> arguments)
        {
            if (arguments.Count != 0)
                throw FailArguments(name);

            return value;
        }
        #endregion

        private StiDevExpressExpressionTranslator(string text, Func<string, string> resolveField,
            Func<string, string> resolveCollection)
        {
            this.text = text ?? string.Empty;
            this.resolveField = resolveField;
            this.resolveCollection = resolveCollection;
        }
    }
}
