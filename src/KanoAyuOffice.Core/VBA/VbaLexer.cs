using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace KanoAyuOffice.Core.VBA;

public enum VbaTokenKind
{
    EOF,
    NewLine,
    Identifier,
    StringLiteral,
    NumberLiteral,
    DateLiteral,
    BracketExpr,

    // Keywords & Declarations
    Option, Explicit, Base, Compare,
    Const, Enum, Type, Dim, Public, Private, Global, Static, Preserve, ReDim,
    Sub, EndSub, Function, EndFunction, Property, EndProperty, Get, Set, Let,
    ByVal, ByRef, Optional, ParamArray, As, New,
    If, Then, ElseIf, Else, EndIf,
    For, To, Step, Next, Each, In,
    Do, While, Until, Loop, Wend,
    With, EndWith,
    Select, Case, EndSelect,
    EndType, EndEnum, End,
    Exit, ExitSub, ExitFunction, ExitProperty, ExitFor, ExitDo,
    On, Error, Resume, GoTo, GoSub, Return,
    Call, Debug, Print, Stop,
    And, Or, Xor, Not, Mod, Eqv, Imp, Is, Like,
    True, False, Nothing, Empty, Null,

    // Operators and Punctuation
    Plus, Minus, Multiply, Divide, IntDivide, Power,
    Equal, NotEqual, Less, Greater, LessEqual, GreaterEqual,
    Ampersand, Dot, Bang, LParen, RParen, Comma, Colon, ColonEqual, SemiColon
}

public sealed class VbaToken
{
    public VbaTokenKind Kind { get; }
    public string Value { get; }
    public int Line { get; }
    public bool AtLineStart { get; }

    public VbaToken(VbaTokenKind kind, string value, int line = 1, bool atLineStart = false)
    {
        Kind = kind;
        Value = value;
        Line = line;
        AtLineStart = atLineStart;
    }

    public override string ToString() => $"{Kind}('{Value}')@L{Line}";
}

public sealed class VbaLexer
{
    private readonly string _source;
    private int _position;
    private int _line = 1;
    private bool _atLineStart = true;
    private bool _atStmtStart = true;

    private char CurrentChar => _position < _source.Length ? _source[_position] : '\0';

    private static readonly Dictionary<string, VbaTokenKind> KeywordMap = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Option"] = VbaTokenKind.Option,
        ["Explicit"] = VbaTokenKind.Explicit,
        ["Base"] = VbaTokenKind.Base,
        ["Compare"] = VbaTokenKind.Compare,
        ["Const"] = VbaTokenKind.Const,
        ["Enum"] = VbaTokenKind.Enum,
        ["Type"] = VbaTokenKind.Type,
        ["Dim"] = VbaTokenKind.Dim,
        ["Public"] = VbaTokenKind.Public,
        ["Private"] = VbaTokenKind.Private,
        ["Global"] = VbaTokenKind.Global,
        ["Static"] = VbaTokenKind.Static,
        ["Preserve"] = VbaTokenKind.Preserve,
        ["ReDim"] = VbaTokenKind.ReDim,
        ["Sub"] = VbaTokenKind.Sub,
        ["Function"] = VbaTokenKind.Function,
        ["Property"] = VbaTokenKind.Property,
        ["Get"] = VbaTokenKind.Get,
        ["Set"] = VbaTokenKind.Set,
        ["Let"] = VbaTokenKind.Let,
        ["ByVal"] = VbaTokenKind.ByVal,
        ["ByRef"] = VbaTokenKind.ByRef,
        ["Optional"] = VbaTokenKind.Optional,
        ["ParamArray"] = VbaTokenKind.ParamArray,
        ["As"] = VbaTokenKind.As,
        ["New"] = VbaTokenKind.New,
        ["If"] = VbaTokenKind.If,
        ["Then"] = VbaTokenKind.Then,
        ["ElseIf"] = VbaTokenKind.ElseIf,
        ["Else"] = VbaTokenKind.Else,
        ["For"] = VbaTokenKind.For,
        ["To"] = VbaTokenKind.To,
        ["Step"] = VbaTokenKind.Step,
        ["Next"] = VbaTokenKind.Next,
        ["Each"] = VbaTokenKind.Each,
        ["In"] = VbaTokenKind.In,
        ["Do"] = VbaTokenKind.Do,
        ["While"] = VbaTokenKind.While,
        ["Until"] = VbaTokenKind.Until,
        ["Loop"] = VbaTokenKind.Loop,
        ["Wend"] = VbaTokenKind.Wend,
        ["With"] = VbaTokenKind.With,
        ["Select"] = VbaTokenKind.Select,
        ["Case"] = VbaTokenKind.Case,
        ["End"] = VbaTokenKind.End,
        ["Exit"] = VbaTokenKind.Exit,
        ["On"] = VbaTokenKind.On,
        ["Error"] = VbaTokenKind.Error,
        ["Resume"] = VbaTokenKind.Resume,
        ["GoTo"] = VbaTokenKind.GoTo,
        ["GoSub"] = VbaTokenKind.GoSub,
        ["Return"] = VbaTokenKind.Return,
        ["Call"] = VbaTokenKind.Call,
        ["Stop"] = VbaTokenKind.Stop,
        ["And"] = VbaTokenKind.And,
        ["Or"] = VbaTokenKind.Or,
        ["Xor"] = VbaTokenKind.Xor,
        ["Not"] = VbaTokenKind.Not,
        ["Mod"] = VbaTokenKind.Mod,
        ["Eqv"] = VbaTokenKind.Eqv,
        ["Imp"] = VbaTokenKind.Imp,
        ["Is"] = VbaTokenKind.Is,
        ["Like"] = VbaTokenKind.Like,
        ["True"] = VbaTokenKind.True,
        ["False"] = VbaTokenKind.False,
        ["Nothing"] = VbaTokenKind.Nothing,
        ["Empty"] = VbaTokenKind.Empty,
        ["Null"] = VbaTokenKind.Null
    };

    public VbaLexer(string source)
    {
        _source = source ?? string.Empty;
    }

    public List<VbaToken> Tokenize()
    {
        var tokens = new List<VbaToken>();

        while (CurrentChar != '\0')
        {
            if (CurrentChar == ' ' || CurrentChar == '\t')
            {
                Advance();
                continue;
            }

            if (CurrentChar == '\r' || CurrentChar == '\n')
            {
                ConsumeNewLine();
                tokens.Add(new VbaToken(VbaTokenKind.NewLine, "\n", _line - 1, _atLineStart));
                _atLineStart = true;
                _atStmtStart = true;
                continue;
            }

            if (CurrentChar == '\'')
            {
                SkipToEndOfLine();
                continue;
            }

            if (CurrentChar == '_' && IsLineContinuation())
            {
                ConsumeLineContinuation();
                continue;
            }

            if (char.IsLetter(CurrentChar) || CurrentChar == '_')
            {
                var identToken = LexIdentifierOrKeyword(tokens);
                if (identToken != null)
                {
                    tokens.Add(identToken);
                }

                continue;
            }

            if (char.IsDigit(CurrentChar) || (CurrentChar == '.' && char.IsDigit(Peek())))
            {
                tokens.Add(LexNumber());
                _atLineStart = false;
                _atStmtStart = false;
                continue;
            }

            if (CurrentChar == '&' && (Peek() == 'H' || Peek() == 'h' || Peek() == 'O' || Peek() == 'o'))
            {
                tokens.Add(LexPrefixedInteger());
                _atLineStart = false;
                _atStmtStart = false;
                continue;
            }

            if (CurrentChar == '"')
            {
                tokens.Add(LexString());
                _atLineStart = false;
                _atStmtStart = false;
                continue;
            }

            if (CurrentChar == '#')
            {
                tokens.Add(LexDateLiteral());
                _atLineStart = false;
                _atStmtStart = false;
                continue;
            }

            if (CurrentChar == '[')
            {
                tokens.Add(LexBracketExpr());
                _atLineStart = false;
                _atStmtStart = false;
                continue;
            }

            var opToken = LexOperatorOrPunctuation();
            if (opToken != null)
            {
                tokens.Add(opToken);
                _atLineStart = false;
                _atStmtStart = opToken.Kind == VbaTokenKind.Colon;
                continue;
            }

            Advance();
        }

        tokens.Add(new VbaToken(VbaTokenKind.EOF, string.Empty, _line, _atLineStart));
        return CombineCompoundKeywords(tokens);
    }

    private void Advance() => _position++;

    private char Peek(int offset = 1)
    {
        int idx = _position + offset;
        return idx >= 0 && idx < _source.Length ? _source[idx] : '\0';
    }

    private void ConsumeNewLine()
    {
        if (CurrentChar == '\r' && Peek() == '\n')
        {
            Advance();
        }

        Advance();
        _line++;
    }

    private void SkipToEndOfLine()
    {
        while (CurrentChar != '\0' && CurrentChar != '\r' && CurrentChar != '\n')
        {
            Advance();
        }
    }

    private bool IsLineContinuation()
    {
        int i = 1;
        while (Peek(i) == ' ' || Peek(i) == '\t')
        {
            i++;
        }

        return Peek(i) == '\r' || Peek(i) == '\n';
    }

    private void ConsumeLineContinuation()
    {
        Advance(); // _
        while (CurrentChar == ' ' || CurrentChar == '\t')
        {
            Advance();
        }

        if (CurrentChar == '\r' || CurrentChar == '\n')
        {
            ConsumeNewLine();
        }
    }

    private VbaToken? LexIdentifierOrKeyword(List<VbaToken> existing)
    {
        bool lineStart = _atLineStart;
        bool stmtStart = _atStmtStart;
        int line = _line;
        int start = _position;

        while (char.IsLetterOrDigit(CurrentChar) || CurrentChar == '_')
        {
            Advance();
        }

        string value = _source.Substring(start, _position - start);

        if (CurrentChar == '$')
        {
            Advance();
            value += "$";
        }

        // Rem comment only at statement start
        if (stmtStart && value.Equals("Rem", StringComparison.OrdinalIgnoreCase) &&
            (CurrentChar == ' ' || CurrentChar == '\t' || CurrentChar == '\r' || CurrentChar == '\n' || CurrentChar == '\0'))
        {
            SkipToEndOfLine();
            return null;
        }

        _atLineStart = false;
        _atStmtStart = false;

        // If preceded by '.', do NOT treat keywords (e.g. .End, .Type, .Next, .Select) as control keywords!
        bool afterDot = existing.Count > 0 && existing[existing.Count - 1].Kind == VbaTokenKind.Dot;
        if (!afterDot && KeywordMap.TryGetValue(value, out var kind))
        {
            return new VbaToken(kind, value, line, lineStart);
        }

        return new VbaToken(VbaTokenKind.Identifier, value, line, lineStart);
    }

    private VbaToken LexNumber()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        int start = _position;

        while (char.IsDigit(CurrentChar))
        {
            Advance();
        }

        if (CurrentChar == '.' && char.IsDigit(Peek()))
        {
            Advance();
            while (char.IsDigit(CurrentChar))
            {
                Advance();
            }
        }
        else if (CurrentChar == '.' && start == _position)
        {
            Advance();
            while (char.IsDigit(CurrentChar))
            {
                Advance();
            }
        }

        if ((CurrentChar == 'e' || CurrentChar == 'E') &&
            (char.IsDigit(Peek()) || Peek() == '+' || Peek() == '-'))
        {
            Advance();
            if (CurrentChar == '+' || CurrentChar == '-')
            {
                Advance();
            }

            while (char.IsDigit(CurrentChar))
            {
                Advance();
            }
        }

        string numText = _source.Substring(start, _position - start);

        // Optional VBA numeric type suffix: % & ! # @
        if (CurrentChar is '%' or '&' or '!' or '#' or '@')
        {
            char next = Peek();
            if (next is '\0' or ' ' or '\t' or '\r' or '\n' or ',' or ')' or ':' or ';' or '=' or '+' or '-' or '*' or '/')
            {
                Advance();
            }
        }

        return new VbaToken(VbaTokenKind.NumberLiteral, numText, line, lineStart);
    }

    private VbaToken LexPrefixedInteger()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        Advance(); // &
        char prefix = char.ToUpperInvariant(CurrentChar);
        Advance(); // H or O

        int start = _position;
        while (IsHexOrOctDigit(CurrentChar, prefix))
        {
            Advance();
        }

        string digits = _source.Substring(start, _position - start);
        if (CurrentChar == '&')
        {
            Advance();
        }

        long parsed = 0;
        if (digits.Length > 0)
        {
            int fromBase = prefix == 'H' ? 16 : 8;
            parsed = Convert.ToInt64(digits, fromBase);
            if (digits.Length <= 4 && parsed >= 0x8000)
            {
                // Keep positive for small hex colors like &HFF0000 unless clearly 16-bit negative;
                // long handles RGB values safely.
            }
        }

        return new VbaToken(VbaTokenKind.NumberLiteral, parsed.ToString(CultureInfo.InvariantCulture), line, lineStart);
    }

    private static bool IsHexOrOctDigit(char ch, char prefix)
    {
        if (prefix == 'O')
        {
            return ch >= '0' && ch <= '7';
        }

        return char.IsDigit(ch) || (ch >= 'a' && ch <= 'f') || (ch >= 'A' && ch <= 'F');
    }

    private VbaToken LexString()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        Advance(); // opening "
        var sb = new StringBuilder();

        while (CurrentChar != '\0' && CurrentChar != '\r' && CurrentChar != '\n')
        {
            if (CurrentChar == '"')
            {
                if (Peek() == '"')
                {
                    sb.Append('"');
                    Advance();
                    Advance();
                    continue;
                }

                Advance();
                break;
            }

            sb.Append(CurrentChar);
            Advance();
        }

        return new VbaToken(VbaTokenKind.StringLiteral, sb.ToString(), line, lineStart);
    }

    private VbaToken LexDateLiteral()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        Advance(); // #
        int start = _position;

        while (CurrentChar != '\0' && CurrentChar != '#' && CurrentChar != '\r' && CurrentChar != '\n')
        {
            Advance();
        }

        string text = _source.Substring(start, _position - start).Trim();
        if (CurrentChar == '#')
        {
            Advance();
        }

        return new VbaToken(VbaTokenKind.DateLiteral, text, line, lineStart);
    }

    private VbaToken LexBracketExpr()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        Advance(); // [
        int start = _position;

        while (CurrentChar != '\0' && CurrentChar != ']' && CurrentChar != '\r' && CurrentChar != '\n')
        {
            Advance();
        }

        string text = _source.Substring(start, _position - start).Trim();
        if (CurrentChar == ']')
        {
            Advance();
        }

        return new VbaToken(VbaTokenKind.BracketExpr, text, line, lineStart);
    }

    private VbaToken? LexOperatorOrPunctuation()
    {
        bool lineStart = _atLineStart;
        int line = _line;
        char c = CurrentChar;
        char p = Peek();

        if (c == '<' && p == '>')
        {
            Advance(); Advance();
            return new VbaToken(VbaTokenKind.NotEqual, "<>", line, lineStart);
        }

        if (c == '<' && p == '=')
        {
            Advance(); Advance();
            return new VbaToken(VbaTokenKind.LessEqual, "<=", line, lineStart);
        }

        if (c == '>' && p == '=')
        {
            Advance(); Advance();
            return new VbaToken(VbaTokenKind.GreaterEqual, ">=", line, lineStart);
        }

        if (c == ':' && p == '=')
        {
            Advance(); Advance();
            return new VbaToken(VbaTokenKind.ColonEqual, ":=", line, lineStart);
        }

        Advance();
        return c switch
        {
            '<' => new VbaToken(VbaTokenKind.Less, "<", line, lineStart),
            '>' => new VbaToken(VbaTokenKind.Greater, ">", line, lineStart),
            '+' => new VbaToken(VbaTokenKind.Plus, "+", line, lineStart),
            '-' => new VbaToken(VbaTokenKind.Minus, "-", line, lineStart),
            '*' => new VbaToken(VbaTokenKind.Multiply, "*", line, lineStart),
            '/' => new VbaToken(VbaTokenKind.Divide, "/", line, lineStart),
            '\\' => new VbaToken(VbaTokenKind.IntDivide, "\\", line, lineStart),
            '^' => new VbaToken(VbaTokenKind.Power, "^", line, lineStart),
            '=' => new VbaToken(VbaTokenKind.Equal, "=", line, lineStart),
            '&' => new VbaToken(VbaTokenKind.Ampersand, "&", line, lineStart),
            '.' => new VbaToken(VbaTokenKind.Dot, ".", line, lineStart),
            '!' => new VbaToken(VbaTokenKind.Bang, "!", line, lineStart),
            '(' => new VbaToken(VbaTokenKind.LParen, "(", line, lineStart),
            ')' => new VbaToken(VbaTokenKind.RParen, ")", line, lineStart),
            ',' => new VbaToken(VbaTokenKind.Comma, ",", line, lineStart),
            ':' => new VbaToken(VbaTokenKind.Colon, ":", line, lineStart),
            ';' => new VbaToken(VbaTokenKind.SemiColon, ";", line, lineStart),
            _ => null
        };
    }

    private static List<VbaToken> CombineCompoundKeywords(List<VbaToken> tokens)
    {
        var result = new List<VbaToken>(tokens.Count);
        for (int i = 0; i < tokens.Count; i++)
        {
            var cur = tokens[i];
            if (cur.Kind == VbaTokenKind.End && i + 1 < tokens.Count)
            {
                var next = tokens[i + 1];
                VbaTokenKind? combined = next.Kind switch
                {
                    VbaTokenKind.Sub => VbaTokenKind.EndSub,
                    VbaTokenKind.Function => VbaTokenKind.EndFunction,
                    VbaTokenKind.Property => VbaTokenKind.EndProperty,
                    VbaTokenKind.If => VbaTokenKind.EndIf,
                    VbaTokenKind.Select => VbaTokenKind.EndSelect,
                    VbaTokenKind.With => VbaTokenKind.EndWith,
                    VbaTokenKind.Type => VbaTokenKind.EndType,
                    VbaTokenKind.Enum => VbaTokenKind.EndEnum,
                    _ => null
                };

                if (combined.HasValue)
                {
                    result.Add(new VbaToken(combined.Value, $"End {next.Value}", cur.Line, cur.AtLineStart));
                    i++;
                    continue;
                }
            }

            if (cur.Kind == VbaTokenKind.Exit && i + 1 < tokens.Count)
            {
                var next = tokens[i + 1];
                VbaTokenKind? combined = next.Kind switch
                {
                    VbaTokenKind.Sub => VbaTokenKind.ExitSub,
                    VbaTokenKind.Function => VbaTokenKind.ExitFunction,
                    VbaTokenKind.Property => VbaTokenKind.ExitProperty,
                    VbaTokenKind.For => VbaTokenKind.ExitFor,
                    VbaTokenKind.Do => VbaTokenKind.ExitDo,
                    _ => null
                };

                if (combined.HasValue)
                {
                    result.Add(new VbaToken(combined.Value, $"Exit {next.Value}", cur.Line, cur.AtLineStart));
                    i++;
                    continue;
                }
            }

            result.Add(cur);
        }

        return result;
    }
}
