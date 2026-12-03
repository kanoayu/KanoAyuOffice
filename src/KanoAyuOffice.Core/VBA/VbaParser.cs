using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace KanoAyuOffice.Core.VBA;

public class VbaParseException : Exception
{
    public VbaParseException(string message) : base(message) { }
}

public sealed class VbaParser
{
    private readonly List<VbaToken> _tokens;
    private readonly HashSet<string> _referencedLabels = new(StringComparer.OrdinalIgnoreCase);
    private int _pos;

    private VbaToken Current => _pos < _tokens.Count ? _tokens[_pos] : _tokens[_tokens.Count - 1];

    public VbaParser(List<VbaToken> tokens)
    {
        _tokens = tokens ?? new List<VbaToken> { new(VbaTokenKind.EOF, string.Empty) };
        CollectReferencedLabels();
    }

    private void CollectReferencedLabels()
    {
        for (int i = 0; i < _tokens.Count - 1; i++)
        {
            if (_tokens[i].Kind is VbaTokenKind.GoTo or VbaTokenKind.Resume or VbaTokenKind.GoSub)
            {
                var next = _tokens[i + 1];
                if (next.Kind is VbaTokenKind.Identifier or VbaTokenKind.NumberLiteral && next.Value != "0")
                {
                    _referencedLabels.Add(next.Value);
                }
            }
        }
    }

    private VbaToken Peek(int offset = 1)
    {
        int idx = _pos + offset;
        return idx >= 0 && idx < _tokens.Count ? _tokens[idx] : _tokens[_tokens.Count - 1];
    }

    private void Advance()
    {
        if (_pos < _tokens.Count)
        {
            _pos++;
        }
    }

    private bool Match(VbaTokenKind kind)
    {
        if (Current.Kind == kind)
        {
            Advance();
            return true;
        }

        return false;
    }

    private VbaToken Consume(VbaTokenKind kind, string errorMsg)
    {
        if (Current.Kind == kind)
        {
            var token = Current;
            Advance();
            return token;
        }

        throw new VbaParseException($"{errorMsg} (Line {Current.Line}). Found {Current.Kind} '{Current.Value}'");
    }

    private string ConsumeName(string errorMsg)
    {
        if (Current.Kind == VbaTokenKind.Identifier)
        {
            string val = Current.Value;
            Advance();
            return val;
        }

        // Allow contextual keywords (Get/Set/Let/Base/Text/Step/Compare/Error/Property) when used as member/type/param name
        if (Current.Kind != VbaTokenKind.EOF && Current.Kind != VbaTokenKind.NewLine && !string.IsNullOrEmpty(Current.Value))
        {
            string val = Current.Value;
            Advance();
            return val;
        }

        throw new VbaParseException($"{errorMsg} (Line {Current.Line}). Found {Current.Kind} '{Current.Value}'");
    }

    private void SkipStatementSeparators()
    {
        while (Match(VbaTokenKind.NewLine) || Match(VbaTokenKind.Colon))
        {
        }
    }

    private bool IsEndOfStatement()
    {
        return Current.Kind is VbaTokenKind.NewLine or VbaTokenKind.Colon or VbaTokenKind.EOF;
    }

    public VbaProgram ParseProgram()
    {
        var program = new VbaProgram();
        SkipStatementSeparators();

        while (Current.Kind != VbaTokenKind.EOF)
        {
            if (Current.Kind == VbaTokenKind.Option)
            {
                ParseOption(program);
                SkipStatementSeparators();
                continue;
            }

            var access = ParseOptionalAccessModifier();

            if (Current.Kind == VbaTokenKind.Sub)
            {
                program.Declarations.Add(ParseSub(access));
            }
            else if (Current.Kind == VbaTokenKind.Function)
            {
                program.Declarations.Add(ParseFunction(access));
            }
            else if (Current.Kind == VbaTokenKind.Property)
            {
                program.Declarations.Add(ParseProperty(access));
            }
            else if (Current.Kind is VbaTokenKind.Dim or VbaTokenKind.Static ||
                     (access != VbaAccessKind.Default && Current.Kind == VbaTokenKind.Identifier))
            {
                program.Declarations.Add(ParseDimOrField(access));
            }
            else if (Current.Kind == VbaTokenKind.Const)
            {
                program.Declarations.Add(ParseConst(access));
            }
            else if (Current.Kind == VbaTokenKind.Enum)
            {
                program.Declarations.Add(ParseEnum());
            }
            else if (Current.Kind == VbaTokenKind.Type)
            {
                program.Declarations.Add(ParseTypeDecl());
            }
            else
            {
                var stmt = ParseStatement();
                if (stmt != null)
                {
                    program.Declarations.Add(stmt);
                }
                else
                {
                    Advance();
                }
            }

            SkipStatementSeparators();
        }

        return program;
    }

    private void ParseOption(VbaProgram program)
    {
        Consume(VbaTokenKind.Option, "Expected 'Option'");
        if (Match(VbaTokenKind.Explicit))
        {
            program.OptionExplicit = true;
            return;
        }

        if (Match(VbaTokenKind.Base))
        {
            if (Current.Kind == VbaTokenKind.NumberLiteral && int.TryParse(Current.Value, out int b))
            {
                program.OptionBase = b == 1 ? 1 : 0;
                Advance();
            }

            return;
        }

        while (!IsEndOfStatement())
        {
            Advance();
        }
    }

    private VbaAccessKind ParseOptionalAccessModifier()
    {
        if (Match(VbaTokenKind.Public)) return VbaAccessKind.Public;
        if (Match(VbaTokenKind.Private)) return VbaAccessKind.Private;
        if (Match(VbaTokenKind.Global)) return VbaAccessKind.Global;
        if (Match(VbaTokenKind.Static)) return VbaAccessKind.Static;
        return VbaAccessKind.Default;
    }

    private VbaSubDecl ParseSub(VbaAccessKind access)
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Sub, "Expected 'Sub'");
        string name = ConsumeName("Expected sub name");
        var parameters = ParseParameters();
        SkipStatementSeparators();

        var body = ParseStatements(VbaTokenKind.EndSub);
        Consume(VbaTokenKind.EndSub, "Expected 'End Sub'");

        return new VbaSubDecl
        {
            Line = line,
            Access = access == VbaAccessKind.Default ? VbaAccessKind.Public : access,
            Name = name,
            Parameters = parameters,
            Body = body
        };
    }

    private VbaFuncDecl ParseFunction(VbaAccessKind access)
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Function, "Expected 'Function'");
        string name = ConsumeName("Expected function name");
        var parameters = ParseParameters();

        string returnType = "Variant";
        if (Match(VbaTokenKind.As))
        {
            returnType = ParseTypeName();
        }

        SkipStatementSeparators();

        var body = ParseStatements(VbaTokenKind.EndFunction);
        Consume(VbaTokenKind.EndFunction, "Expected 'End Function'");

        return new VbaFuncDecl
        {
            Line = line,
            Access = access == VbaAccessKind.Default ? VbaAccessKind.Public : access,
            Name = name,
            ReturnType = returnType,
            Parameters = parameters,
            Body = body
        };
    }

    private VbaPropertyDecl ParseProperty(VbaAccessKind access)
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Property, "Expected 'Property'");

        var propKind = VbaPropertyKind.Get;
        if (Match(VbaTokenKind.Get)) propKind = VbaPropertyKind.Get;
        else if (Match(VbaTokenKind.Let)) propKind = VbaPropertyKind.Let;
        else if (Match(VbaTokenKind.Set)) propKind = VbaPropertyKind.Set;

        string name = ConsumeName("Expected property name");
        var parameters = ParseParameters();

        string returnType = "Variant";
        if (Match(VbaTokenKind.As))
        {
            returnType = ParseTypeName();
        }

        SkipStatementSeparators();
        var body = ParseStatements(VbaTokenKind.EndProperty);
        Consume(VbaTokenKind.EndProperty, "Expected 'End Property'");

        return new VbaPropertyDecl
        {
            Line = line,
            Access = access == VbaAccessKind.Default ? VbaAccessKind.Public : access,
            PropKind = propKind,
            Name = name,
            ReturnType = returnType,
            Parameters = parameters,
            Body = body
        };
    }

    private string ParseTypeName()
    {
        string typeName = ConsumeName("Expected type name");
        while (Match(VbaTokenKind.Dot))
        {
            typeName += "." + ConsumeName("Expected nested type name");
        }

        if (Current.Kind == VbaTokenKind.LParen && Peek(1).Kind == VbaTokenKind.RParen)
        {
            Advance();
            Advance();
            typeName += "()";
        }

        if (Match(VbaTokenKind.Multiply))
        {
            // Fixed-length string e.g. String * 10
            if (Current.Kind == VbaTokenKind.NumberLiteral || Current.Kind == VbaTokenKind.Identifier)
            {
                Advance();
            }
        }

        return typeName;
    }

    private List<VbaParamDecl> ParseParameters()
    {
        var parameters = new List<VbaParamDecl>();
        if (!Match(VbaTokenKind.LParen))
        {
            return parameters;
        }

        if (Current.Kind != VbaTokenKind.RParen)
        {
            do
            {
                bool isOptional = Match(VbaTokenKind.Optional);
                var passKind = VbaParamPassKind.ByRef;
                if (Match(VbaTokenKind.ByVal)) passKind = VbaParamPassKind.ByVal;
                else if (Match(VbaTokenKind.ByRef)) passKind = VbaParamPassKind.ByRef;

                bool isParamArray = Match(VbaTokenKind.ParamArray);
                string paramName = ConsumeName("Expected parameter name");

                if (Current.Kind == VbaTokenKind.LParen && Peek(1).Kind == VbaTokenKind.RParen)
                {
                    Advance();
                    Advance();
                }

                string typeName = "Variant";
                if (Match(VbaTokenKind.As))
                {
                    typeName = ParseTypeName();
                }

                VbaExpr? defaultVal = null;
                if (Match(VbaTokenKind.Equal))
                {
                    defaultVal = ParseExpression();
                }

                parameters.Add(new VbaParamDecl
                {
                    Name = paramName,
                    TypeName = typeName,
                    PassKind = passKind,
                    IsOptional = isOptional,
                    IsParamArray = isParamArray,
                    DefaultValue = defaultVal
                });
            }
            while (Match(VbaTokenKind.Comma));
        }

        Consume(VbaTokenKind.RParen, "Expected ')' after parameters");
        return parameters;
    }

    private List<VbaNode> ParseStatements(
        VbaTokenKind endToken,
        VbaTokenKind endToken2 = VbaTokenKind.EOF,
        VbaTokenKind endToken3 = VbaTokenKind.EOF,
        VbaTokenKind endToken4 = VbaTokenKind.EOF)
    {
        var statements = new List<VbaNode>();
        SkipStatementSeparators();

        while (Current.Kind != VbaTokenKind.EOF &&
               Current.Kind != endToken &&
               Current.Kind != endToken2 &&
               Current.Kind != endToken3 &&
               Current.Kind != endToken4)
        {
            var stmt = ParseStatement();
            if (stmt != null)
            {
                statements.Add(stmt);
            }

            SkipStatementSeparators();
        }

        return statements;
    }

    private VbaNode? ParseStatement()
    {
        if (IsEndOfStatement())
        {
            return null;
        }

        // Line label at start of physical line (e.g. ErrHandler: or 10:)
        if (Current.AtLineStart &&
            Current.Kind is VbaTokenKind.Identifier or VbaTokenKind.NumberLiteral &&
            Peek(1).Kind == VbaTokenKind.Colon)
        {
            bool afterColonNewLine = Peek(2).Kind is VbaTokenKind.NewLine or VbaTokenKind.EOF;
            if (afterColonNewLine || _referencedLabels.Contains(Current.Value) || Current.Kind == VbaTokenKind.NumberLiteral)
            {
                int line = Current.Line;
                string label = Current.Value;
                Advance();
                Advance(); // consume :
                return new VbaLabelStmt { Line = line, Name = label };
            }
        }

        if (Current.AtLineStart && Current.Kind == VbaTokenKind.NumberLiteral &&
            Peek(1).Kind is not (VbaTokenKind.Plus or VbaTokenKind.Minus or VbaTokenKind.Equal or VbaTokenKind.ColonEqual))
        {
            int line = Current.Line;
            string label = Current.Value;
            Advance();
            return new VbaLabelStmt { Line = line, Name = label };
        }

        return Current.Kind switch
        {
            VbaTokenKind.Dim or VbaTokenKind.Static => ParseDimOrField(Match(VbaTokenKind.Static) ? VbaAccessKind.Static : VbaAccessKind.Default),
            VbaTokenKind.ReDim => ParseReDim(),
            VbaTokenKind.Const => ParseConst(VbaAccessKind.Default),
            VbaTokenKind.If => ParseIf(),
            VbaTokenKind.For => ParseFor(),
            VbaTokenKind.Do => ParseDo(),
            VbaTokenKind.While => ParseWhile(),
            VbaTokenKind.With => ParseWith(),
            VbaTokenKind.Select => ParseSelect(),
            VbaTokenKind.Call => ParseCallStmt(),
            VbaTokenKind.Set => ParseSetOrLetStmt(isSet: true),
            VbaTokenKind.Let => ParseSetOrLetStmt(isSet: false),
            VbaTokenKind.On => ParseOnError(),
            VbaTokenKind.GoTo => ParseGoTo(),
            VbaTokenKind.Resume => ParseResume(),
            VbaTokenKind.ExitSub => MakeExit(VbaExitKind.Sub),
            VbaTokenKind.ExitFunction => MakeExit(VbaExitKind.Function),
            VbaTokenKind.ExitProperty => MakeExit(VbaExitKind.Property),
            VbaTokenKind.ExitFor => MakeExit(VbaExitKind.For),
            VbaTokenKind.ExitDo => MakeExit(VbaExitKind.Do),
            VbaTokenKind.End => ParseEndStmt(),
            VbaTokenKind.Stop => ParseStopStmt(),
            _ => ParseAssignOrExpr()
        };
    }

    private VbaNode MakeExit(VbaExitKind kind)
    {
        int line = Current.Line;
        Advance();
        return new VbaExitStmt { Line = line, Kind = kind };
    }

    private VbaNode ParseEndStmt()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.End, "Expected 'End'");
        return new VbaEndStmt { Line = line };
    }

    private VbaNode? ParseStopStmt()
    {
        Advance();
        return null;
    }

    private VbaDimStmt ParseDimOrField(VbaAccessKind access)
    {
        int line = Current.Line;
        if (Current.Kind is VbaTokenKind.Dim or VbaTokenKind.Static)
        {
            Advance();
        }

        var items = ParseVarDeclList();
        var first = items.FirstOrDefault();
        return new VbaDimStmt
        {
            Line = line,
            Access = access,
            VarName = first?.VarName ?? string.Empty,
            TypeName = first?.TypeName ?? "Variant",
            Variables = items
        };
    }

    private VbaReDimStmt ParseReDim()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.ReDim, "Expected 'ReDim'");
        bool preserve = Match(VbaTokenKind.Preserve);
        var items = ParseVarDeclList();
        return new VbaReDimStmt
        {
            Line = line,
            Preserve = preserve,
            Variables = items
        };
    }

    private List<VbaVarDeclItem> ParseVarDeclList()
    {
        var list = new List<VbaVarDeclItem>();
        do
        {
            string varName = ConsumeName("Expected variable name");
            var item = new VbaVarDeclItem { VarName = varName };

            if (Match(VbaTokenKind.LParen))
            {
                item.IsArray = true;
                if (Current.Kind != VbaTokenKind.RParen)
                {
                    do
                    {
                        var firstExpr = ParseExpression();
                        if (Match(VbaTokenKind.To))
                        {
                            var upper = ParseExpression();
                            item.Bounds.Add(new VbaArrayDimBound { Lower = firstExpr, Upper = upper });
                        }
                        else
                        {
                            item.Bounds.Add(new VbaArrayDimBound { Lower = null, Upper = firstExpr });
                        }
                    }
                    while (Match(VbaTokenKind.Comma));
                }

                Consume(VbaTokenKind.RParen, "Expected ')' after array bounds");
            }

            if (Match(VbaTokenKind.As))
            {
                if (Match(VbaTokenKind.New))
                {
                    item.IsNew = true;
                }

                item.TypeName = ParseTypeName();
            }

            list.Add(item);
        }
        while (Match(VbaTokenKind.Comma));

        return list;
    }

    private VbaConstStmt ParseConst(VbaAccessKind access)
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Const, "Expected 'Const'");
        var items = new List<VbaConstItem>();

        do
        {
            string name = ConsumeName("Expected constant name");
            string typeName = "Variant";
            if (Match(VbaTokenKind.As))
            {
                typeName = ParseTypeName();
            }

            Consume(VbaTokenKind.Equal, "Expected '=' in Const");
            var val = ParseExpression();
            items.Add(new VbaConstItem { Name = name, TypeName = typeName, Value = val });
        }
        while (Match(VbaTokenKind.Comma));

        return new VbaConstStmt { Line = line, Access = access, Items = items };
    }

    private VbaEnumDecl ParseEnum()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Enum, "Expected 'Enum'");
        string name = ConsumeName("Expected Enum name");
        SkipStatementSeparators();

        var members = new List<(string Name, VbaExpr? Value)>();
        while (Current.Kind != VbaTokenKind.EOF && Current.Kind != VbaTokenKind.EndEnum)
        {
            string memberName = ConsumeName("Expected Enum member name");
            VbaExpr? val = null;
            if (Match(VbaTokenKind.Equal))
            {
                val = ParseExpression();
            }

            members.Add((memberName, val));
            SkipStatementSeparators();
        }

        Consume(VbaTokenKind.EndEnum, "Expected 'End Enum'");
        return new VbaEnumDecl { Line = line, Name = name, Members = members };
    }

    private VbaTypeDecl ParseTypeDecl()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Type, "Expected 'Type'");
        string name = ConsumeName("Expected Type name");
        SkipStatementSeparators();

        var fields = new List<(string FieldName, string TypeName)>();
        while (Current.Kind != VbaTokenKind.EOF && Current.Kind != VbaTokenKind.EndType)
        {
            string fieldName = ConsumeName("Expected field name");
            string fieldType = "Variant";
            if (Match(VbaTokenKind.As))
            {
                fieldType = ParseTypeName();
            }

            fields.Add((fieldName, fieldType));
            SkipStatementSeparators();
        }

        Consume(VbaTokenKind.EndType, "Expected 'End Type'");
        return new VbaTypeDecl { Line = line, Name = name, Fields = fields };
    }

    private VbaIfStmt ParseIf()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.If, "Expected 'If'");
        var condition = ParseExpression();
        Consume(VbaTokenKind.Then, "Expected 'Then'");

        // Single-line If detection
        if (Current.Kind != VbaTokenKind.NewLine && Current.Kind != VbaTokenKind.EOF)
        {
            // Check for edge case "If cond Then :" followed immediately by NewLine -> treat as single-line empty or multi-line?
            if (Current.Kind == VbaTokenKind.Colon && Peek(1).Kind == VbaTokenKind.NewLine)
            {
                Advance();
                return ParseBlockIfBody(line, condition);
            }

            var thenInline = new List<VbaNode>();
            while (Current.Kind != VbaTokenKind.NewLine && Current.Kind != VbaTokenKind.EOF && Current.Kind != VbaTokenKind.Else)
            {
                var st = ParseStatement();
                if (st != null) thenInline.Add(st);
                while (Match(VbaTokenKind.Colon)) { }
            }

            var elseInline = new List<VbaNode>();
            if (Match(VbaTokenKind.Else))
            {
                while (Current.Kind != VbaTokenKind.NewLine && Current.Kind != VbaTokenKind.EOF)
                {
                    var st = ParseStatement();
                    if (st != null) elseInline.Add(st);
                    while (Match(VbaTokenKind.Colon)) { }
                }
            }

            return new VbaIfStmt
            {
                Line = line,
                Condition = condition,
                ThenBody = thenInline,
                ElseBody = elseInline
            };
        }

        return ParseBlockIfBody(line, condition);
    }

    private VbaIfStmt ParseBlockIfBody(int line, VbaExpr condition)
    {
        SkipStatementSeparators();
        var thenBody = ParseStatements(VbaTokenKind.ElseIf, VbaTokenKind.Else, VbaTokenKind.EndIf);
        var elseIfs = new List<(VbaExpr Condition, List<VbaNode> Body)>();

        while (Match(VbaTokenKind.ElseIf))
        {
            var eiCond = ParseExpression();
            Consume(VbaTokenKind.Then, "Expected 'Then'");
            SkipStatementSeparators();
            var eiBody = ParseStatements(VbaTokenKind.ElseIf, VbaTokenKind.Else, VbaTokenKind.EndIf);
            elseIfs.Add((eiCond, eiBody));
        }

        var elseBody = new List<VbaNode>();
        if (Match(VbaTokenKind.Else))
        {
            SkipStatementSeparators();
            elseBody = ParseStatements(VbaTokenKind.EndIf);
        }

        Consume(VbaTokenKind.EndIf, "Expected 'End If'");
        return new VbaIfStmt
        {
            Line = line,
            Condition = condition,
            ThenBody = thenBody,
            ElseIfs = elseIfs,
            ElseBody = elseBody
        };
    }

    private VbaNode ParseFor()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.For, "Expected 'For'");

        if (Match(VbaTokenKind.Each))
        {
            string varName = ConsumeName("Expected variable name");
            Consume(VbaTokenKind.In, "Expected 'In'");
            var col = ParseExpression();
            SkipStatementSeparators();
            var body = ParseStatements(VbaTokenKind.Next);
            Consume(VbaTokenKind.Next, "Expected 'Next'");
            if (Current.Kind == VbaTokenKind.Identifier)
            {
                Advance();
            }

            return new VbaForEachStmt { Line = line, VarName = varName, Collection = col, Body = body };
        }

        string loopVar = ConsumeName("Expected variable name");
        Consume(VbaTokenKind.Equal, "Expected '='");
        var start = ParseExpression();
        Consume(VbaTokenKind.To, "Expected 'To'");
        var end = ParseExpression();

        VbaExpr? step = null;
        if (Match(VbaTokenKind.Step))
        {
            step = ParseExpression();
        }

        SkipStatementSeparators();
        var forBody = ParseStatements(VbaTokenKind.Next);
        Consume(VbaTokenKind.Next, "Expected 'Next'");
        if (Current.Kind == VbaTokenKind.Identifier)
        {
            Advance();
        }

        return new VbaForStmt
        {
            Line = line,
            VarName = loopVar,
            StartExpr = start,
            EndExpr = end,
            StepExpr = step,
            Body = forBody
        };
    }

    private VbaDoLoopStmt ParseDo()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Do, "Expected 'Do'");
        bool isDoWhile = true;
        VbaExpr? whileCond = null;
        VbaExpr? untilCond = null;

        if (Match(VbaTokenKind.While))
        {
            whileCond = ParseExpression();
        }
        else if (Match(VbaTokenKind.Until))
        {
            untilCond = ParseExpression();
        }

        SkipStatementSeparators();
        var body = ParseStatements(VbaTokenKind.Loop);
        Consume(VbaTokenKind.Loop, "Expected 'Loop'");

        if (whileCond == null && untilCond == null)
        {
            if (Match(VbaTokenKind.While))
            {
                whileCond = ParseExpression();
                isDoWhile = false;
            }
            else if (Match(VbaTokenKind.Until))
            {
                untilCond = ParseExpression();
                isDoWhile = false;
            }
        }

        return new VbaDoLoopStmt
        {
            Line = line,
            WhileCondition = whileCond,
            UntilCondition = untilCond,
            IsDoWhile = isDoWhile,
            Body = body
        };
    }

    private VbaDoLoopStmt ParseWhile()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.While, "Expected 'While'");
        var cond = ParseExpression();
        SkipStatementSeparators();
        var body = ParseStatements(VbaTokenKind.Wend);
        Consume(VbaTokenKind.Wend, "Expected 'Wend'");

        return new VbaDoLoopStmt
        {
            Line = line,
            WhileCondition = cond,
            IsDoWhile = true,
            Body = body
        };
    }

    private VbaWithStmt ParseWith()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.With, "Expected 'With'");
        var target = ParseExpression();
        SkipStatementSeparators();
        var body = ParseStatements(VbaTokenKind.EndWith);
        Consume(VbaTokenKind.EndWith, "Expected 'End With'");
        return new VbaWithStmt { Line = line, Target = target, Body = body };
    }

    private VbaSelectStmt ParseSelect()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Select, "Expected 'Select'");
        Consume(VbaTokenKind.Case, "Expected 'Case'");
        var test = ParseExpression();
        SkipStatementSeparators();

        var cases = new List<VbaSelectCaseArm>();
        List<VbaNode>? elseBody = null;

        while (Match(VbaTokenKind.Case))
        {
            if (Match(VbaTokenKind.Else))
            {
                SkipStatementSeparators();
                elseBody = ParseStatements(VbaTokenKind.EndSelect);
                break;
            }

            var arm = new VbaSelectCaseArm();
            do
            {
                arm.Conditions.Add(ParseCaseCondition());
            }
            while (Match(VbaTokenKind.Comma));

            SkipStatementSeparators();
            arm.Body = ParseStatements(VbaTokenKind.Case, VbaTokenKind.EndSelect);
            cases.Add(arm);
        }

        Consume(VbaTokenKind.EndSelect, "Expected 'End Select'");
        return new VbaSelectStmt { Line = line, TestExpr = test, Cases = cases, CaseElseBody = elseBody };
    }

    private VbaCaseCondition ParseCaseCondition()
    {
        if (Match(VbaTokenKind.Is))
        {
            string op = Current.Value;
            if (Current.Kind is VbaTokenKind.Equal or VbaTokenKind.NotEqual or
                VbaTokenKind.Less or VbaTokenKind.Greater or
                VbaTokenKind.LessEqual or VbaTokenKind.GreaterEqual)
            {
                Advance();
            }
            else
            {
                throw new VbaParseException($"Expected comparison operator after 'Is' at line {Current.Line}");
            }

            return new VbaCaseIsCondition { Operator = op, Value = ParseExpression() };
        }

        var first = ParseExpression();
        if (Match(VbaTokenKind.To))
        {
            var high = ParseExpression();
            return new VbaCaseRangeCondition { Low = first, High = high };
        }

        return new VbaCaseValueCondition { Value = first };
    }

    private VbaOnErrorStmt ParseOnError()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.On, "Expected 'On'");
        Consume(VbaTokenKind.Error, "Expected 'Error'");

        if (Match(VbaTokenKind.Resume))
        {
            Consume(VbaTokenKind.Next, "Expected 'Next' after 'On Error Resume'");
            return new VbaOnErrorStmt { Line = line, Kind = VbaErrorHandlerKind.ResumeNext };
        }

        Consume(VbaTokenKind.GoTo, "Expected 'GoTo' or 'Resume Next' after 'On Error'");
        if (Current.Kind == VbaTokenKind.NumberLiteral && Current.Value == "0")
        {
            Advance();
            return new VbaOnErrorStmt { Line = line, Kind = VbaErrorHandlerKind.ResetToDefault };
        }

        string label = ConsumeName("Expected error handler label");
        return new VbaOnErrorStmt
        {
            Line = line,
            Kind = VbaErrorHandlerKind.GoToLabel,
            TargetLabel = label
        };
    }

    private VbaGoToStmt ParseGoTo()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.GoTo, "Expected 'GoTo'");
        string label = ConsumeName("Expected label after GoTo");
        return new VbaGoToStmt { Line = line, Label = label };
    }

    private VbaResumeStmt ParseResume()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Resume, "Expected 'Resume'");
        if (Match(VbaTokenKind.Next))
        {
            return new VbaResumeStmt { Line = line, Kind = VbaResumeKind.Next };
        }

        if (!IsEndOfStatement())
        {
            string label = ConsumeName("Expected label after Resume");
            return new VbaResumeStmt { Line = line, Kind = VbaResumeKind.Label, TargetLabel = label };
        }

        return new VbaResumeStmt { Line = line, Kind = VbaResumeKind.Retry };
    }

    private VbaNode ParseCallStmt()
    {
        int line = Current.Line;
        Consume(VbaTokenKind.Call, "Expected 'Call'");
        var target = ParsePrimary();

        if (target is VbaCallExpr callExpr)
        {
            return new VbaCallStmt
            {
                Line = line,
                Name = callExpr.Name,
                Arguments = callExpr.Arguments,
                NamedArgs = callExpr.NamedArgs
            };
        }

        if (target is VbaIndexExpr idxExpr && idxExpr.Object is VbaMemberExpr mem)
        {
            return new VbaCallStmt
            {
                Line = line,
                TargetExpr = mem,
                Name = mem.MemberName,
                Arguments = idxExpr.Indices,
                NamedArgs = idxExpr.NamedArgs
            };
        }

        if (target is VbaIdentExpr ident)
        {
            return new VbaCallStmt { Line = line, Name = ident.Name };
        }

        if (target is VbaMemberExpr mExpr)
        {
            return new VbaCallStmt { Line = line, TargetExpr = mExpr, Name = mExpr.MemberName };
        }

        return new VbaExprStmt { Line = line, Expr = target };
    }

    private VbaAssignStmt ParseSetOrLetStmt(bool isSet)
    {
        int line = Current.Line;
        Advance(); // Set or Let
        var target = ParsePrimary();
        Consume(VbaTokenKind.Equal, "Expected '=' in assignment");
        var value = ParseExpression();
        return new VbaAssignStmt { Line = line, IsSet = isSet, Target = target, Value = value };
    }

    private VbaNode ParseAssignOrExpr()
    {
        int line = Current.Line;
        var lhs = ParsePrimary();

        if (Match(VbaTokenKind.Equal))
        {
            var right = ParseExpression();
            return new VbaAssignStmt { Line = line, IsSet = false, Target = lhs, Value = right };
        }

        // Sub or method call without parentheses:
        // e.g., MsgBox "Hello", vbInformation
        // e.g., Debug.Print "A="; x; y
        // e.g., ws.Range("A1").Copy Destination:=ws.Range("B1")
        if (!IsEndOfStatement() && Current.Kind != VbaTokenKind.Else)
        {
            var (args, namedArgs) = ParseParenlessArgList();
            if (lhs is VbaIdentExpr id)
            {
                return new VbaCallStmt
                {
                    Line = line,
                    Name = id.Name,
                    Arguments = args,
                    NamedArgs = namedArgs
                };
            }

            if (lhs is VbaMemberExpr mem)
            {
                return new VbaCallStmt
                {
                    Line = line,
                    TargetExpr = mem,
                    Name = mem.MemberName,
                    Arguments = args,
                    NamedArgs = namedArgs
                };
            }

            if (lhs is VbaWithMemberExpr wMem)
            {
                return new VbaCallStmt
                {
                    Line = line,
                    TargetExpr = wMem,
                    Name = wMem.MemberName,
                    Arguments = args,
                    NamedArgs = namedArgs
                };
            }
        }

        // Convert zero-arg bare ident/member call in statement position into call stmt
        if (lhs is VbaCallExpr callExpr)
        {
            return new VbaCallStmt
            {
                Line = line,
                Name = callExpr.Name,
                Arguments = callExpr.Arguments,
                NamedArgs = callExpr.NamedArgs
            };
        }

        return new VbaExprStmt { Line = line, Expr = lhs };
    }

    private (List<VbaExpr> positional, List<VbaArgExpr> named) ParseParenlessArgList()
    {
        var args = new List<VbaExpr>();
        var named = new List<VbaArgExpr>();

        while (!IsEndOfStatement() && Current.Kind != VbaTokenKind.Else)
        {
            if (Current.Kind is VbaTokenKind.Comma or VbaTokenKind.SemiColon)
            {
                named.Add(new VbaArgExpr { Value = new VbaLiteralExpr { Value = VbaMissingValue.Instance } });
                Advance();
                continue;
            }

            var arg = ParseSingleArgument();
            named.Add(arg);
            if (arg.Value != null) args.Add(arg.Value);

            if (Current.Kind is VbaTokenKind.Comma or VbaTokenKind.SemiColon)
            {
                Advance();
                if (IsEndOfStatement() || Current.Kind == VbaTokenKind.Else)
                {
                    break;
                }
            }
            else
            {
                break;
            }
        }

        return (args, named);
    }

    private (List<VbaExpr> positional, List<VbaArgExpr> named) ParseParenArgList()
    {
        var args = new List<VbaExpr>();
        var named = new List<VbaArgExpr>();

        if (Current.Kind == VbaTokenKind.RParen)
        {
            return (args, named);
        }

        while (Current.Kind != VbaTokenKind.RParen && Current.Kind != VbaTokenKind.EOF)
        {
            if (Current.Kind == VbaTokenKind.Comma)
            {
                named.Add(new VbaArgExpr { Value = new VbaLiteralExpr { Value = VbaMissingValue.Instance } });
                args.Add(new VbaLiteralExpr { Value = VbaMissingValue.Instance });
                Advance();
                if (Current.Kind == VbaTokenKind.RParen)
                {
                    named.Add(new VbaArgExpr { Value = new VbaLiteralExpr { Value = VbaMissingValue.Instance } });
                    args.Add(new VbaLiteralExpr { Value = VbaMissingValue.Instance });
                    break;
                }

                continue;
            }

            var arg = ParseSingleArgument();
            named.Add(arg);
            if (arg.Value != null) args.Add(arg.Value);

            if (!Match(VbaTokenKind.Comma))
            {
                break;
            }

            if (Current.Kind == VbaTokenKind.RParen)
            {
                named.Add(new VbaArgExpr { Value = new VbaLiteralExpr { Value = VbaMissingValue.Instance } });
                args.Add(new VbaLiteralExpr { Value = VbaMissingValue.Instance });
                break;
            }
        }

        return (args, named);
    }

    private VbaArgExpr ParseSingleArgument()
    {
        if (Current.Kind == VbaTokenKind.Identifier && Peek(1).Kind == VbaTokenKind.ColonEqual)
        {
            string paramName = Current.Value;
            Advance();
            Advance(); // :=
            return new VbaArgExpr
            {
                NamedParam = paramName,
                Value = ParseExpression()
            };
        }

        return new VbaArgExpr { Value = ParseExpression() };
    }

    // --- Expression Grammar (Precedence from lowest to highest) ---

    public VbaExpr ParseExpression() => ParseImp();

    private VbaExpr ParseImp()
    {
        var left = ParseEqv();
        while (Match(VbaTokenKind.Imp))
        {
            var right = ParseEqv();
            left = new VbaBinaryExpr { Left = left, Operator = "Imp", Right = right };
        }

        return left;
    }

    private VbaExpr ParseEqv()
    {
        var left = ParseXor();
        while (Match(VbaTokenKind.Eqv))
        {
            var right = ParseXor();
            left = new VbaBinaryExpr { Left = left, Operator = "Eqv", Right = right };
        }

        return left;
    }

    private VbaExpr ParseXor()
    {
        var left = ParseOr();
        while (Match(VbaTokenKind.Xor))
        {
            var right = ParseOr();
            left = new VbaBinaryExpr { Left = left, Operator = "Xor", Right = right };
        }

        return left;
    }

    private VbaExpr ParseOr()
    {
        var left = ParseAnd();
        while (Match(VbaTokenKind.Or))
        {
            var right = ParseAnd();
            left = new VbaBinaryExpr { Left = left, Operator = "Or", Right = right };
        }

        return left;
    }

    private VbaExpr ParseAnd()
    {
        var left = ParseNot();
        while (Match(VbaTokenKind.And))
        {
            var right = ParseNot();
            left = new VbaBinaryExpr { Left = left, Operator = "And", Right = right };
        }

        return left;
    }

    private VbaExpr ParseNot()
    {
        if (Match(VbaTokenKind.Not))
        {
            return new VbaUnaryExpr { Operator = "Not", Operand = ParseNot() };
        }

        return ParseComparison();
    }

    private VbaExpr ParseComparison()
    {
        var left = ParseConcat();
        while (Current.Kind is VbaTokenKind.Equal or VbaTokenKind.NotEqual or
               VbaTokenKind.Less or VbaTokenKind.Greater or
               VbaTokenKind.LessEqual or VbaTokenKind.GreaterEqual or
               VbaTokenKind.Is or VbaTokenKind.Like)
        {
            string op = Current.Value;
            Advance();
            var right = ParseConcat();
            left = new VbaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private VbaExpr ParseConcat()
    {
        var left = ParseAddition();
        while (Match(VbaTokenKind.Ampersand))
        {
            var right = ParseAddition();
            left = new VbaBinaryExpr { Left = left, Operator = "&", Right = right };
        }

        return left;
    }

    private VbaExpr ParseAddition()
    {
        var left = ParseMod();
        while (Current.Kind is VbaTokenKind.Plus or VbaTokenKind.Minus)
        {
            string op = Current.Value;
            Advance();
            var right = ParseMod();
            left = new VbaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private VbaExpr ParseMod()
    {
        var left = ParseIntDivide();
        while (Match(VbaTokenKind.Mod))
        {
            var right = ParseIntDivide();
            left = new VbaBinaryExpr { Left = left, Operator = "Mod", Right = right };
        }

        return left;
    }

    private VbaExpr ParseIntDivide()
    {
        var left = ParseMultiplication();
        while (Match(VbaTokenKind.IntDivide))
        {
            var right = ParseMultiplication();
            left = new VbaBinaryExpr { Left = left, Operator = "\\", Right = right };
        }

        return left;
    }

    private VbaExpr ParseMultiplication()
    {
        var left = ParseUnarySign();
        while (Current.Kind is VbaTokenKind.Multiply or VbaTokenKind.Divide)
        {
            string op = Current.Value;
            Advance();
            var right = ParseUnarySign();
            left = new VbaBinaryExpr { Left = left, Operator = op, Right = right };
        }

        return left;
    }

    private VbaExpr ParseUnarySign()
    {
        if (Match(VbaTokenKind.Minus))
        {
            return new VbaUnaryExpr { Operator = "-", Operand = ParseUnarySign() };
        }

        if (Match(VbaTokenKind.Plus))
        {
            return ParseUnarySign();
        }

        return ParsePower();
    }

    private VbaExpr ParsePower()
    {
        var left = ParsePrimary();
        while (Match(VbaTokenKind.Power))
        {
            var right = ParseUnarySign();
            left = new VbaBinaryExpr { Left = left, Operator = "^", Right = right };
        }

        return left;
    }

    private VbaExpr ParsePrimary()
    {
        VbaExpr expr;
        int line = Current.Line;

        if (Match(VbaTokenKind.LParen))
        {
            expr = ParseExpression();
            Consume(VbaTokenKind.RParen, "Expected ')'");
        }
        else if (Match(VbaTokenKind.New))
        {
            string typeName = ParseTypeName();
            expr = new VbaNewExpr { Line = line, TypeName = typeName };
        }
        else if (Match(VbaTokenKind.Dot))
        {
            string member = ConsumeName("Expected member name after '.'");
            expr = new VbaWithMemberExpr { Line = line, MemberName = member };
        }
        else if (Match(VbaTokenKind.Bang))
        {
            string member = ConsumeName("Expected member name after '!'");
            expr = new VbaWithBangExpr { Line = line, MemberName = member };
        }
        else if (Current.Kind == VbaTokenKind.NumberLiteral)
        {
            string val = Current.Value;
            Advance();
            if (val.Contains('.') || val.Contains('e') || val.Contains('E'))
            {
                double d = double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out double dv) ? dv : 0.0;
                expr = new VbaLiteralExpr { Line = line, Value = d };
            }
            else if (int.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out int iv))
            {
                expr = new VbaLiteralExpr { Line = line, Value = iv };
            }
            else if (long.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out long lv))
            {
                expr = new VbaLiteralExpr { Line = line, Value = (double)lv };
            }
            else
            {
                expr = new VbaLiteralExpr { Line = line, Value = 0 };
            }
        }
        else if (Current.Kind == VbaTokenKind.StringLiteral)
        {
            expr = new VbaLiteralExpr { Line = line, Value = Current.Value };
            Advance();
        }
        else if (Current.Kind == VbaTokenKind.DateLiteral)
        {
            string text = Current.Value;
            Advance();
            DateTime dt = DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed)
                ? parsed
                : (DateTime.TryParse(text, out var localParsed) ? localParsed : DateTime.Today);
            expr = new VbaLiteralExpr { Line = line, Value = dt };
        }
        else if (Current.Kind == VbaTokenKind.BracketExpr)
        {
            string text = Current.Value;
            Advance();
            expr = new VbaEvaluateExpr { Line = line, Expression = text };
        }
        else if (Match(VbaTokenKind.True))
        {
            expr = new VbaLiteralExpr { Line = line, Value = true };
        }
        else if (Match(VbaTokenKind.False))
        {
            expr = new VbaLiteralExpr { Line = line, Value = false };
        }
        else if (Match(VbaTokenKind.Nothing))
        {
            expr = new VbaLiteralExpr { Line = line, Value = null };
        }
        else if (Match(VbaTokenKind.Empty))
        {
            expr = new VbaLiteralExpr { Line = line, Value = null };
        }
        else if (Match(VbaTokenKind.Null))
        {
            expr = new VbaLiteralExpr { Line = line, Value = DBNull.Value };
        }
        else if (Current.Kind == VbaTokenKind.Identifier || Current.Kind is VbaTokenKind.DateLiteral or VbaTokenKind.Error)
        {
            string name = Current.Value;
            Advance();
            expr = new VbaIdentExpr { Line = line, Name = name };
        }
        else
        {
            throw new VbaParseException($"Unexpected token {Current.Kind} '{Current.Value}' at line {Current.Line}");
        }

        // Postfix chain: .Member, !Member, (Args)
        while (true)
        {
            if (Match(VbaTokenKind.Dot))
            {
                string memName = ConsumeName("Expected member name after '.'");
                expr = new VbaMemberExpr { Line = Current.Line, Object = expr, MemberName = memName };
            }
            else if (Match(VbaTokenKind.Bang))
            {
                string memName = ConsumeName("Expected key name after '!'");
                expr = new VbaIndexExpr
                {
                    Line = Current.Line,
                    Object = expr,
                    Indices = new List<VbaExpr> { new VbaLiteralExpr { Value = memName } }
                };
            }
            else if (Match(VbaTokenKind.LParen))
            {
                var (args, namedArgs) = ParseParenArgList();
                Consume(VbaTokenKind.RParen, "Expected ')' after arguments");

                if (expr is VbaIdentExpr idExpr)
                {
                    expr = new VbaCallExpr
                    {
                        Line = line,
                        Name = idExpr.Name,
                        Arguments = args,
                        NamedArgs = namedArgs
                    };
                }
                else
                {
                    expr = new VbaIndexExpr
                    {
                        Line = line,
                        Object = expr,
                        Indices = args,
                        NamedArgs = namedArgs
                    };
                }
            }
            else
            {
                break;
            }
        }

        return expr;
    }
}

public sealed class VbaMissingValue
{
    public static readonly VbaMissingValue Instance = new();
    private VbaMissingValue() { }
}
