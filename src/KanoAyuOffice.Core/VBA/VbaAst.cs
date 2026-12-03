using System.Collections.Generic;

namespace KanoAyuOffice.Core.VBA;

public enum VbaAccessKind
{
    Default,
    Public,
    Private,
    Global,
    Static
}

public enum VbaParamPassKind
{
    ByRef,
    ByVal
}

public enum VbaExitKind
{
    Sub,
    Function,
    Property,
    For,
    Do
}

public enum VbaErrorHandlerKind
{
    ResetToDefault,
    ResumeNext,
    GoToLabel
}

public enum VbaResumeKind
{
    Retry,
    Next,
    Label
}

public abstract class VbaNode
{
    public int Line { get; set; }
}

public sealed class VbaProgram : VbaNode
{
    public bool OptionExplicit { get; set; }
    public int OptionBase { get; set; }
    public List<VbaNode> Declarations { get; set; } = new();
}

public sealed class VbaParamDecl : VbaNode
{
    public string Name { get; set; } = string.Empty;
    public string TypeName { get; set; } = "Variant";
    public VbaParamPassKind PassKind { get; set; } = VbaParamPassKind.ByRef;
    public bool IsOptional { get; set; }
    public bool IsParamArray { get; set; }
    public VbaExpr? DefaultValue { get; set; }
}

public sealed class VbaSubDecl : VbaNode
{
    public VbaAccessKind Access { get; set; } = VbaAccessKind.Public;
    public string Name { get; set; } = string.Empty;
    public List<VbaParamDecl> Parameters { get; set; } = new();
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaFuncDecl : VbaNode
{
    public VbaAccessKind Access { get; set; } = VbaAccessKind.Public;
    public string Name { get; set; } = string.Empty;
    public string ReturnType { get; set; } = "Variant";
    public List<VbaParamDecl> Parameters { get; set; } = new();
    public List<VbaNode> Body { get; set; } = new();
}

public enum VbaPropertyKind
{
    Get,
    Let,
    Set
}

public sealed class VbaPropertyDecl : VbaNode
{
    public VbaAccessKind Access { get; set; } = VbaAccessKind.Public;
    public VbaPropertyKind PropKind { get; set; }
    public string Name { get; set; } = string.Empty;
    public string ReturnType { get; set; } = "Variant";
    public List<VbaParamDecl> Parameters { get; set; } = new();
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaArrayDimBound
{
    public VbaExpr? Lower { get; set; }
    public VbaExpr Upper { get; set; } = null!;
}

public sealed class VbaVarDeclItem
{
    public string VarName { get; set; } = string.Empty;
    public string TypeName { get; set; } = "Variant";
    public bool IsArray { get; set; }
    public bool IsNew { get; set; }
    public List<VbaArrayDimBound> Bounds { get; set; } = new();
}

public sealed class VbaDimStmt : VbaNode
{
    public VbaAccessKind Access { get; set; } = VbaAccessKind.Default;
    public string VarName { get; set; } = string.Empty;
    public string TypeName { get; set; } = "Variant";
    public List<VbaVarDeclItem> Variables { get; set; } = new();
}

public sealed class VbaReDimStmt : VbaNode
{
    public bool Preserve { get; set; }
    public List<VbaVarDeclItem> Variables { get; set; } = new();
}

public sealed class VbaConstItem
{
    public string Name { get; set; } = string.Empty;
    public string TypeName { get; set; } = "Variant";
    public VbaExpr Value { get; set; } = null!;
}

public sealed class VbaConstStmt : VbaNode
{
    public VbaAccessKind Access { get; set; } = VbaAccessKind.Default;
    public List<VbaConstItem> Items { get; set; } = new();
}

public sealed class VbaEnumDecl : VbaNode
{
    public string Name { get; set; } = string.Empty;
    public List<(string Name, VbaExpr? Value)> Members { get; set; } = new();
}

public sealed class VbaTypeDecl : VbaNode
{
    public string Name { get; set; } = string.Empty;
    public List<(string FieldName, string TypeName)> Fields { get; set; } = new();
}

public sealed class VbaAssignStmt : VbaNode
{
    public bool IsSet { get; set; }
    public VbaExpr Target { get; set; } = null!;
    public VbaExpr Value { get; set; } = null!;
}

public sealed class VbaIfStmt : VbaNode
{
    public VbaExpr Condition { get; set; } = null!;
    public List<VbaNode> ThenBody { get; set; } = new();
    public List<(VbaExpr Condition, List<VbaNode> Body)> ElseIfs { get; set; } = new();
    public List<VbaNode> ElseBody { get; set; } = new();
}

public sealed class VbaForStmt : VbaNode
{
    public string VarName { get; set; } = string.Empty;
    public VbaExpr StartExpr { get; set; } = null!;
    public VbaExpr EndExpr { get; set; } = null!;
    public VbaExpr? StepExpr { get; set; }
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaForEachStmt : VbaNode
{
    public string VarName { get; set; } = string.Empty;
    public VbaExpr Collection { get; set; } = null!;
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaDoLoopStmt : VbaNode
{
    public VbaExpr? WhileCondition { get; set; }
    public VbaExpr? UntilCondition { get; set; }
    public bool IsDoWhile { get; set; } = true;
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaWithStmt : VbaNode
{
    public VbaExpr Target { get; set; } = null!;
    public List<VbaNode> Body { get; set; } = new();
}

public abstract class VbaCaseCondition { }

public sealed class VbaCaseValueCondition : VbaCaseCondition
{
    public VbaExpr Value { get; set; } = null!;
}

public sealed class VbaCaseRangeCondition : VbaCaseCondition
{
    public VbaExpr Low { get; set; } = null!;
    public VbaExpr High { get; set; } = null!;
}

public sealed class VbaCaseIsCondition : VbaCaseCondition
{
    public string Operator { get; set; } = "=";
    public VbaExpr Value { get; set; } = null!;
}

public sealed class VbaSelectCaseArm
{
    public List<VbaCaseCondition> Conditions { get; set; } = new();
    public List<VbaNode> Body { get; set; } = new();
}

public sealed class VbaSelectStmt : VbaNode
{
    public VbaExpr TestExpr { get; set; } = null!;
    public List<VbaSelectCaseArm> Cases { get; set; } = new();
    public List<VbaNode>? CaseElseBody { get; set; }
}

public sealed class VbaExitStmt : VbaNode
{
    public VbaExitKind Kind { get; set; }
}

public sealed class VbaOnErrorStmt : VbaNode
{
    public VbaErrorHandlerKind Kind { get; set; }
    public string TargetLabel { get; set; } = string.Empty;
}

public sealed class VbaGoToStmt : VbaNode
{
    public string Label { get; set; } = string.Empty;
}

public sealed class VbaResumeStmt : VbaNode
{
    public VbaResumeKind Kind { get; set; }
    public string TargetLabel { get; set; } = string.Empty;
}

public sealed class VbaLabelStmt : VbaNode
{
    public string Name { get; set; } = string.Empty;
}

public sealed class VbaEndStmt : VbaNode { }

public sealed class VbaArgExpr
{
    public string? NamedParam { get; set; }
    public VbaExpr? Value { get; set; }
}

public sealed class VbaCallStmt : VbaNode
{
    public string Name { get; set; } = string.Empty;
    public VbaExpr? TargetExpr { get; set; }
    public List<VbaExpr> Arguments { get; set; } = new();
    public List<VbaArgExpr> NamedArgs { get; set; } = new();
}

public sealed class VbaExprStmt : VbaNode
{
    public VbaExpr Expr { get; set; } = null!;
}

// --- Expressions ---
public abstract class VbaExpr : VbaNode { }

public sealed class VbaLiteralExpr : VbaExpr
{
    public object? Value { get; set; }
}

public sealed class VbaIdentExpr : VbaExpr
{
    public string Name { get; set; } = string.Empty;
}

public sealed class VbaWithMemberExpr : VbaExpr
{
    public string MemberName { get; set; } = string.Empty;
}

public sealed class VbaWithBangExpr : VbaExpr
{
    public string MemberName { get; set; } = string.Empty;
}

public sealed class VbaNewExpr : VbaExpr
{
    public string TypeName { get; set; } = string.Empty;
}

public sealed class VbaEvaluateExpr : VbaExpr
{
    public string Expression { get; set; } = string.Empty;
}

public sealed class VbaBinaryExpr : VbaExpr
{
    public VbaExpr Left { get; set; } = null!;
    public string Operator { get; set; } = string.Empty;
    public VbaExpr Right { get; set; } = null!;
}

public sealed class VbaUnaryExpr : VbaExpr
{
    public string Operator { get; set; } = string.Empty;
    public VbaExpr Operand { get; set; } = null!;
}

public sealed class VbaCallExpr : VbaExpr
{
    public string Name { get; set; } = string.Empty;
    public List<VbaExpr> Arguments { get; set; } = new();
    public List<VbaArgExpr> NamedArgs { get; set; } = new();
}

public sealed class VbaMemberExpr : VbaExpr
{
    public VbaExpr Object { get; set; } = null!;
    public string MemberName { get; set; } = string.Empty;
}

public sealed class VbaIndexExpr : VbaExpr
{
    public VbaExpr Object { get; set; } = null!;
    public List<VbaExpr> Indices { get; set; } = new();
    public List<VbaArgExpr> NamedArgs { get; set; } = new();
}
