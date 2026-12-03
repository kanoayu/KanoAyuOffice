namespace KanoAyuOffice.Core.Excel.Formula;

public enum FormulaTokenKind
{
    Eof,
    Number,
    String,
    Bool,
    Error,
    Identifier,
    CellRef,
    QuotedSheetName,
    LParen,
    RParen,
    LBrace,
    RBrace,
    Comma,
    Semicolon,
    Colon,
    Bang,
    Hash,
    Plus,
    Minus,
    Multiply,
    Divide,
    Power,
    Percent,
    Ampersand,
    Equal,
    NotEqual,
    Less,
    Greater,
    LessEqual,
    GreaterEqual
}

public readonly record struct FormulaToken(FormulaTokenKind Kind, string Value);

public sealed class FormulaLexer
{
    private readonly string _src;
    private int _pos;

    public FormulaLexer(string source)
    {
        _src = source ?? string.Empty;
    }

    private char Current => _pos < _src.Length ? _src[_pos] : '\0';
    private char Peek(int offset = 1) => _pos + offset < _src.Length ? _src[_pos + offset] : '\0';

    public List<FormulaToken> Tokenize()
    {
        var tokens = new List<FormulaToken>();
        while (_pos < _src.Length)
        {
            char c = Current;
            if (char.IsWhiteSpace(c))
            {
                _pos++;
                continue;
            }

            if (c == '"')
            {
                tokens.Add(ReadString());
                continue;
            }

            if (c == '\'')
            {
                tokens.Add(ReadQuotedSheet());
                continue;
            }

            if (c == '#')
            {
                if (IsErrorStart())
                {
                    tokens.Add(ReadErrorLiteral());
                    continue;
                }

                _pos++;
                tokens.Add(new FormulaToken(FormulaTokenKind.Hash, "#"));
                continue;
            }

            if (char.IsDigit(c) || (c == '.' && char.IsDigit(Peek())))
            {
                tokens.Add(ReadNumber());
                continue;
            }

            if (char.IsLetter(c) || c == '$' || c == '_')
            {
                tokens.Add(ReadIdentOrRef());
                continue;
            }

            tokens.Add(ReadOperator());
        }

        tokens.Add(new FormulaToken(FormulaTokenKind.Eof, string.Empty));
        return tokens;
    }

    private FormulaToken ReadString()
    {
        _pos++;
        var sb = new System.Text.StringBuilder();
        while (_pos < _src.Length)
        {
            char c = Current;
            if (c == '"')
            {
                if (Peek() == '"')
                {
                    sb.Append('"');
                    _pos += 2;
                    continue;
                }

                _pos++;
                break;
            }

            sb.Append(c);
            _pos++;
        }

        return new FormulaToken(FormulaTokenKind.String, sb.ToString());
    }

    private FormulaToken ReadQuotedSheet()
    {
        _pos++;
        var sb = new System.Text.StringBuilder();
        while (_pos < _src.Length)
        {
            char c = Current;
            if (c == '\'')
            {
                if (Peek() == '\'')
                {
                    sb.Append('\'');
                    _pos += 2;
                    continue;
                }

                _pos++;
                break;
            }

            sb.Append(c);
            _pos++;
        }

        return new FormulaToken(FormulaTokenKind.QuotedSheetName, sb.ToString());
    }

    private bool IsErrorStart()
    {
        string rem = _src.Substring(_pos);
        return rem.StartsWith("#DIV/0!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#N/A", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#NAME?", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#NULL!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#NUM!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#REF!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#VALUE!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#CALC!", StringComparison.OrdinalIgnoreCase)
            || rem.StartsWith("#SPILL!", StringComparison.OrdinalIgnoreCase);
    }

    private FormulaToken ReadErrorLiteral()
    {
        string[] errors = { "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#CALC!", "#SPILL!" };
        string rem = _src.Substring(_pos);
        foreach (string err in errors)
        {
            if (rem.StartsWith(err, StringComparison.OrdinalIgnoreCase))
            {
                _pos += err.Length;
                return new FormulaToken(FormulaTokenKind.Error, err.ToUpperInvariant());
            }
        }

        _pos++;
        return new FormulaToken(FormulaTokenKind.Hash, "#");
    }

    private FormulaToken ReadNumber()
    {
        int start = _pos;
        while (char.IsDigit(Current)) _pos++;
        if (Current == '.')
        {
            _pos++;
            while (char.IsDigit(Current)) _pos++;
        }

        if ((Current == 'e' || Current == 'E') && (char.IsDigit(Peek()) || Peek() == '+' || Peek() == '-'))
        {
            _pos++;
            if (Current == '+' || Current == '-') _pos++;
            while (char.IsDigit(Current)) _pos++;
        }

        return new FormulaToken(FormulaTokenKind.Number, _src.Substring(start, _pos - start));
    }

    private FormulaToken ReadIdentOrRef()
    {
        int start = _pos;
        if (Current == '$') _pos++;
        while (char.IsLetterOrDigit(Current) || Current == '_' || Current == '.' || Current == '$')
        {
            _pos++;
        }

        string val = _src.Substring(start, _pos - start);
        if (Current != '(' && (val.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || val.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
        {
            return new FormulaToken(FormulaTokenKind.Bool, val.ToUpperInvariant());
        }

        if (Current != '(' && Current != '!' && IsCellOrRowColToken(val))
        {
            return new FormulaToken(FormulaTokenKind.CellRef, val);
        }

        return new FormulaToken(FormulaTokenKind.Identifier, val);
    }

    private static bool IsCellOrRowColToken(string token)
    {
        if (string.IsNullOrEmpty(token)) return false;

        int i = 0;
        if (token[i] == '$') i++;
        int letters = 0;
        while (i < token.Length && char.IsLetter(token[i]))
        {
            letters++;
            i++;
        }

        if (letters > 0 && letters <= 3 && i == token.Length)
        {
            return false; // Wait until ':' check in parser for pure column A:A
        }

        if (letters == 0 || letters > 3) return false;
        if (i < token.Length && token[i] == '$') i++;
        int digits = 0;
        while (i < token.Length && char.IsDigit(token[i]))
        {
            digits++;
            i++;
        }

        return digits > 0 && i == token.Length;
    }

    private FormulaToken ReadOperator()
    {
        char c = Current;
        char p = Peek();

        if (c == '<' && p == '>') { _pos += 2; return new FormulaToken(FormulaTokenKind.NotEqual, "<>"); }
        if (c == '<' && p == '=') { _pos += 2; return new FormulaToken(FormulaTokenKind.LessEqual, "<="); }
        if (c == '>' && p == '=') { _pos += 2; return new FormulaToken(FormulaTokenKind.GreaterEqual, ">="); }

        _pos++;
        return c switch
        {
            '(' => new FormulaToken(FormulaTokenKind.LParen, "("),
            ')' => new FormulaToken(FormulaTokenKind.RParen, ")"),
            '{' => new FormulaToken(FormulaTokenKind.LBrace, "{"),
            '}' => new FormulaToken(FormulaTokenKind.RBrace, "}"),
            ',' => new FormulaToken(FormulaTokenKind.Comma, ","),
            ';' => new FormulaToken(FormulaTokenKind.Semicolon, ";"),
            ':' => new FormulaToken(FormulaTokenKind.Colon, ":"),
            '!' => new FormulaToken(FormulaTokenKind.Bang, "!"),
            '+' => new FormulaToken(FormulaTokenKind.Plus, "+"),
            '-' => new FormulaToken(FormulaTokenKind.Minus, "-"),
            '*' => new FormulaToken(FormulaTokenKind.Multiply, "*"),
            '/' => new FormulaToken(FormulaTokenKind.Divide, "/"),
            '^' => new FormulaToken(FormulaTokenKind.Power, "^"),
            '%' => new FormulaToken(FormulaTokenKind.Percent, "%"),
            '&' => new FormulaToken(FormulaTokenKind.Ampersand, "&"),
            '=' => new FormulaToken(FormulaTokenKind.Equal, "="),
            '<' => new FormulaToken(FormulaTokenKind.Less, "<"),
            '>' => new FormulaToken(FormulaTokenKind.Greater, ">"),
            _ => new FormulaToken(FormulaTokenKind.Identifier, c.ToString())
        };
    }
}
