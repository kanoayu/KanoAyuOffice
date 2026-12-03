using System.Globalization;
using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Excel.Formula;

public sealed class FormulaParser
{
    private readonly List<FormulaToken> _tokens;
    private int _pos;

    public FormulaParser(List<FormulaToken> tokens)
    {
        _tokens = tokens;
    }

    private FormulaToken Current => _pos < _tokens.Count ? _tokens[_pos] : _tokens[^1];
    private FormulaToken Peek(int offset = 1) => _pos + offset < _tokens.Count ? _tokens[_pos + offset] : _tokens[^1];

    public FormulaExpr Parse()
    {
        if (Current.Kind == FormulaTokenKind.Eof)
        {
            return new FormulaLiteralExpr { Value = FormulaValue.Blank };
        }

        return ParseComparison();
    }

    private FormulaExpr ParseComparison()
    {
        var left = ParseConcat();
        while (Current.Kind is FormulaTokenKind.Equal or FormulaTokenKind.NotEqual
               or FormulaTokenKind.Less or FormulaTokenKind.Greater
               or FormulaTokenKind.LessEqual or FormulaTokenKind.GreaterEqual)
        {
            string op = Current.Value;
            _pos++;
            var right = ParseConcat();
            left = new FormulaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private FormulaExpr ParseConcat()
    {
        var left = ParseAddSub();
        while (Current.Kind == FormulaTokenKind.Ampersand)
        {
            _pos++;
            var right = ParseAddSub();
            left = new FormulaBinaryExpr { Left = left, Operator = "&", Right = right };
        }

        return left;
    }

    private FormulaExpr ParseAddSub()
    {
        var left = ParseMulDiv();
        while (Current.Kind is FormulaTokenKind.Plus or FormulaTokenKind.Minus)
        {
            string op = Current.Value;
            _pos++;
            var right = ParseMulDiv();
            left = new FormulaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private FormulaExpr ParseMulDiv()
    {
        var left = ParsePower();
        while (Current.Kind is FormulaTokenKind.Multiply or FormulaTokenKind.Divide)
        {
            string op = Current.Value;
            _pos++;
            var right = ParsePower();
            left = new FormulaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private FormulaExpr ParsePower()
    {
        var left = ParseUnary();
        while (Current.Kind == FormulaTokenKind.Power)
        {
            _pos++;
            var right = ParseUnary();
            left = new FormulaBinaryExpr { Left = left, Operator = "^", Right = right };
        }

        return left;
    }

    private FormulaExpr ParseUnary()
    {
        if (Current.Kind is FormulaTokenKind.Plus or FormulaTokenKind.Minus)
        {
            string op = Current.Value;
            _pos++;
            return new FormulaUnaryExpr { Operator = op, Operand = ParseUnary(), IsPostfix = false };
        }

        return ParsePostfix();
    }

    private FormulaExpr ParsePostfix()
    {
        var expr = ParseRange();
        while (Current.Kind == FormulaTokenKind.Percent || Current.Kind == FormulaTokenKind.LParen)
        {
            if (Current.Kind == FormulaTokenKind.Percent)
            {
                _pos++;
                expr = new FormulaUnaryExpr { Operator = "%", Operand = expr, IsPostfix = true };
                continue;
            }

            if (Current.Kind == FormulaTokenKind.LParen)
            {
                var args = ParseArgumentList();
                expr = new FormulaInvokeExpr { Target = expr, Arguments = args };
            }
        }

        return expr;
    }

    private FormulaExpr ParseRange()
    {
        var left = ParsePrimary();
        if (Current.Kind == FormulaTokenKind.Colon)
        {
            _pos++;
            var right = ParsePrimary();
            if (left is FormulaRefExpr lRef && right is FormulaRefExpr rRef && string.IsNullOrEmpty(rRef.SheetName))
            {
                return new FormulaRefExpr
                {
                    SheetName = lRef.SheetName,
                    EndSheetName = lRef.EndSheetName,
                    StartRef = lRef.StartRef,
                    EndRef = rRef.EndRef ?? rRef.StartRef,
                    IsSpillRef = lRef.IsSpillRef || rRef.IsSpillRef
                };
            }

            return new FormulaRangeOpExpr { Left = left, Right = right };
        }

        return left;
    }

    private FormulaExpr ParsePrimary()
    {
        if (Current.Kind == FormulaTokenKind.LParen)
        {
            _pos++;
            var inner = Parse();
            if (Current.Kind == FormulaTokenKind.RParen) _pos++;
            return inner;
        }

        if (Current.Kind == FormulaTokenKind.LBrace)
        {
            return ParseArrayLiteral();
        }

        if (Current.Kind == FormulaTokenKind.Number)
        {
            double.TryParse(Current.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double num);
            _pos++;
            return new FormulaLiteralExpr { Value = FormulaValue.FromNumber(num) };
        }

        if (Current.Kind == FormulaTokenKind.String)
        {
            string val = Current.Value;
            _pos++;
            return new FormulaLiteralExpr { Value = FormulaValue.FromText(val) };
        }

        if (Current.Kind == FormulaTokenKind.Bool)
        {
            bool b = Current.Value.Equals("TRUE", StringComparison.OrdinalIgnoreCase);
            _pos++;
            return new FormulaLiteralExpr { Value = FormulaValue.FromBool(b) };
        }

        if (Current.Kind == FormulaTokenKind.Error)
        {
            string err = Current.Value;
            _pos++;
            return new FormulaLiteralExpr { Value = FormulaValue.FromErrorString(err) };
        }

        if (Current.Kind == FormulaTokenKind.QuotedSheetName)
        {
            string sheetName = Current.Value;
            _pos++;
            if (Current.Kind == FormulaTokenKind.Bang)
            {
                _pos++;
                return ParseSheetTargetRef(sheetName, null);
            }

            return new FormulaNameExpr { Name = sheetName };
        }

        if (Current.Kind == FormulaTokenKind.CellRef)
        {
            string refStr = Current.Value;
            _pos++;
            bool isSpill = Current.Kind == FormulaTokenKind.Hash;
            if (isSpill) _pos++;
            return new FormulaRefExpr { StartRef = refStr, IsSpillRef = isSpill };
        }

        if (Current.Kind == FormulaTokenKind.Identifier)
        {
            string name = Current.Value;
            if (Peek().Kind == FormulaTokenKind.LParen)
            {
                _pos++;
                var args = ParseArgumentList();
                return new FormulaCallExpr { FunctionName = name, Arguments = args };
            }

            if (Peek().Kind == FormulaTokenKind.Bang)
            {
                _pos += 2;
                return ParseSheetTargetRef(name, null);
            }

            if (Peek().Kind == FormulaTokenKind.Colon && Peek(2).Kind == FormulaTokenKind.Identifier && Peek(3).Kind == FormulaTokenKind.Bang)
            {
                string endSheet = Peek(2).Value;
                _pos += 4;
                return ParseSheetTargetRef(name, endSheet);
            }

            _pos++;
            if (IsColumnOrRowToken(name) && Current.Kind == FormulaTokenKind.Colon)
            {
                return new FormulaRefExpr { StartRef = name };
            }

            bool isSpill = Current.Kind == FormulaTokenKind.Hash;
            if (isSpill)
            {
                _pos++;
                return new FormulaRefExpr { StartRef = name, IsSpillRef = true };
            }

            return new FormulaNameExpr { Name = name };
        }

        _pos++;
        return new FormulaLiteralExpr { Value = FormulaValue.FromError(FormulaErrorKind.Value) };
    }

    private FormulaExpr ParseSheetTargetRef(string startSheet, string? endSheet)
    {
        if (Current.Kind == FormulaTokenKind.CellRef || Current.Kind == FormulaTokenKind.Identifier)
        {
            string startRef = Current.Value;
            _pos++;
            string? endRef = null;
            if (Current.Kind == FormulaTokenKind.Colon &&
                (Peek().Kind == FormulaTokenKind.CellRef || Peek().Kind == FormulaTokenKind.Identifier))
            {
                _pos++;
                endRef = Current.Value;
                _pos++;
            }

            bool isSpill = Current.Kind == FormulaTokenKind.Hash;
            if (isSpill) _pos++;

            return new FormulaRefExpr
            {
                SheetName = startSheet,
                EndSheetName = endSheet,
                StartRef = startRef,
                EndRef = endRef,
                IsSpillRef = isSpill
            };
        }

        return new FormulaLiteralExpr { Value = FormulaValue.FromError(FormulaErrorKind.Ref) };
    }

    private FormulaExpr ParseArrayLiteral()
    {
        _pos++; // '{'
        var rows = new List<List<FormulaExpr>>();
        var currentRow = new List<FormulaExpr>();

        while (Current.Kind != FormulaTokenKind.RBrace && Current.Kind != FormulaTokenKind.Eof)
        {
            currentRow.Add(Parse());
            if (Current.Kind == FormulaTokenKind.Comma)
            {
                _pos++;
                continue;
            }

            if (Current.Kind == FormulaTokenKind.Semicolon)
            {
                rows.Add(currentRow);
                currentRow = new List<FormulaExpr>();
                _pos++;
                continue;
            }

            break;
        }

        if (currentRow.Count > 0)
        {
            rows.Add(currentRow);
        }

        if (Current.Kind == FormulaTokenKind.RBrace) _pos++;
        return new FormulaArrayExpr { Rows = rows };
    }

    private List<FormulaExpr> ParseArgumentList()
    {
        _pos++; // '('
        var args = new List<FormulaExpr>();
        if (Current.Kind == FormulaTokenKind.RParen)
        {
            _pos++;
            return args;
        }

        while (Current.Kind != FormulaTokenKind.Eof)
        {
            if (Current.Kind == FormulaTokenKind.Comma)
            {
                args.Add(new FormulaLiteralExpr { Value = FormulaValue.Omitted });
                _pos++;
                continue;
            }

            if (Current.Kind == FormulaTokenKind.RParen)
            {
                args.Add(new FormulaLiteralExpr { Value = FormulaValue.Omitted });
                break;
            }

            args.Add(Parse());
            if (Current.Kind == FormulaTokenKind.Comma)
            {
                _pos++;
                continue;
            }

            break;
        }

        if (Current.Kind == FormulaTokenKind.RParen) _pos++;
        return args;
    }

    private static bool IsColumnOrRowToken(string token)
    {
        return Regex.IsMatch(token, @"^\$?[A-Za-z]{1,3}$") || Regex.IsMatch(token, @"^\$?[0-9]+$");
    }
}
