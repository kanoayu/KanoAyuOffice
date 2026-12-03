using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.VBA;

public sealed class VbaInterpreter
{
    private sealed class VbaExitControlException : Exception
    {
        public VbaExitKind Kind { get; }
        public VbaExitControlException(VbaExitKind kind) => Kind = kind;
    }

    private sealed class VbaGoToException : Exception
    {
        public string Label { get; }
        public bool IsResumeNext { get; }
        public VbaGoToException(string label, bool isResumeNext = false)
        {
            Label = label;
            IsResumeNext = isResumeNext;
        }
    }

    private sealed class ProcedureFrame
    {
        public string ProcName { get; }
        public Dictionary<string, object?> Variables { get; } = new(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> DeclaredVars { get; } = new(StringComparer.OrdinalIgnoreCase);
        public VbaErrorHandlerKind ErrorKind { get; set; } = VbaErrorHandlerKind.ResetToDefault;
        public string ErrorLabel { get; set; } = string.Empty;
        public bool InErrorHandler { get; set; }
        public bool HasByValReturn { get; set; }
        public bool OptionExplicit { get; set; }

        public ProcedureFrame(string procName, bool optionExplicit)
        {
            ProcName = procName;
            OptionExplicit = optionExplicit;
        }
    }

    private readonly VbaRuntime _runtime;
    private readonly Dictionary<string, object?> _globals = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _declaredGlobals = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, object?> _constants = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, VbaEnumDecl> _enums = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, VbaTypeDecl> _types = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (VbaSubDecl Decl, bool OptionExplicit)> _subs = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (VbaFuncDecl Decl, bool OptionExplicit)> _funcs = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (VbaPropertyDecl Decl, bool OptionExplicit)> _propGets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (VbaPropertyDecl Decl, bool OptionExplicit)> _propLets = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (VbaPropertyDecl Decl, bool OptionExplicit)> _propSets = new(StringComparer.OrdinalIgnoreCase);

    private readonly Stack<ProcedureFrame> _callStack = new();
    private readonly Stack<object?> _withStack = new();
    private int _optionBase;
    private bool _moduleOptionExplicit;
    private int _stepCount;
    private const int MaxSteps = 500_000;

    public VbaInterpreter(VbaRuntime runtime)
    {
        _runtime = runtime;
        var root = new ProcedureFrame("<Module>", false);
        _callStack.Push(root);
    }

    public void Execute(VbaProgram program)
    {
        _moduleOptionExplicit = program.OptionExplicit;
        _optionBase = program.OptionBase;

        foreach (var decl in program.Declarations)
        {
            switch (decl)
            {
                case VbaSubDecl sub:
                    _subs[sub.Name] = (sub, program.OptionExplicit);
                    break;
                case VbaFuncDecl func:
                    _funcs[func.Name] = (func, program.OptionExplicit);
                    break;
                case VbaPropertyDecl prop:
                    RegisterProperty(prop, program.OptionExplicit);
                    break;
                case VbaEnumDecl enumDecl:
                    RegisterEnum(enumDecl);
                    break;
                case VbaTypeDecl typeDecl:
                    _types[typeDecl.Name] = typeDecl;
                    break;
                case VbaConstStmt constStmt:
                    ExecConst(constStmt, isModuleLevel: true);
                    break;
                case VbaDimStmt dimStmt:
                    ExecDim(dimStmt, isModuleLevel: true);
                    break;
                default:
                    ExecStatement(decl);
                    break;
            }
        }
    }

    public void ExecutePrograms(IEnumerable<VbaProgram> programs)
    {
        foreach (var p in programs)
        {
            Execute(p);
        }
    }

    private void RegisterProperty(VbaPropertyDecl prop, bool optExplicit)
    {
        switch (prop.PropKind)
        {
            case VbaPropertyKind.Get: _propGets[prop.Name] = (prop, optExplicit); break;
            case VbaPropertyKind.Let: _propLets[prop.Name] = (prop, optExplicit); break;
            case VbaPropertyKind.Set: _propSets[prop.Name] = (prop, optExplicit); break;
        }
    }

    private void RegisterEnum(VbaEnumDecl decl)
    {
        _enums[decl.Name] = decl;
        long nextVal = 0;
        var enumObj = new VbaUdtInstance(new VbaTypeDecl { Name = decl.Name });

        foreach (var (mName, expr) in decl.Members)
        {
            if (expr != null)
            {
                nextVal = (long)VbaValueHelper.ToDouble(EvalExpr(expr));
            }

            _constants[mName] = (int)nextVal;
            enumObj.SetMember(mName, (int)nextVal);
            nextVal++;
        }

        _constants[decl.Name] = enumObj;
    }

    public void ExecuteSub(string name, params object?[] args)
    {
        if (!_subs.TryGetValue(name, out var entry))
        {
            throw new VbaRuntimeException($"Sub not found: {name}");
        }

        var (sub, optExplicit) = entry;
        InvokeProcedure(name, sub.Parameters, sub.Body, optExplicit, hasReturn: false, args);
    }

    public object? ExecuteFunction(string name, params object?[] args)
    {
        if (_funcs.TryGetValue(name, out var entry))
        {
            return InvokeProcedure(name, entry.Decl.Parameters, entry.Decl.Body, entry.OptionExplicit, hasReturn: true, args);
        }

        if (_propGets.TryGetValue(name, out var propEntry))
        {
            return InvokeProcedure(name, propEntry.Decl.Parameters, propEntry.Decl.Body, propEntry.OptionExplicit, hasReturn: true, args);
        }

        throw new VbaRuntimeException($"Function not found: {name}");
    }

    private object? InvokeProcedure(
        string procName,
        List<VbaParamDecl> parameters,
        List<VbaNode> body,
        bool optExplicit,
        bool hasReturn,
        object?[] args)
    {
        var frame = new ProcedureFrame(procName, optExplicit) { HasByValReturn = hasReturn };
        if (hasReturn)
        {
            frame.Variables[procName] = null;
            frame.DeclaredVars.Add(procName);
        }

        BindParameters(frame, parameters, args);
        _callStack.Push(frame);

        try
        {
            RunProcedureBody(body, frame);
            return hasReturn && frame.Variables.TryGetValue(procName, out var ret) ? ret : null;
        }
        finally
        {
            _callStack.Pop();
        }
    }

    private void BindParameters(ProcedureFrame frame, List<VbaParamDecl> parameters, object?[] args)
    {
        for (int i = 0; i < parameters.Count; i++)
        {
            var p = parameters[i];
            frame.DeclaredVars.Add(p.Name);

            if (p.IsParamArray)
            {
                var tail = args.Skip(i).ToList();
                frame.Variables[p.Name] = VbaArray.From1D(tail, 0);
                break;
            }

            if (i < args.Length && args[i] is not VbaMissingValue)
            {
                frame.Variables[p.Name] = args[i];
            }
            else if (p.IsOptional)
            {
                frame.Variables[p.Name] = p.DefaultValue != null ? EvalExpr(p.DefaultValue) : VbaMissingValue.Instance;
            }
            else
            {
                frame.Variables[p.Name] = null;
            }
        }
    }

    private void RunProcedureBody(List<VbaNode> body, ProcedureFrame frame)
    {
        try
        {
            ExecStatementList(body, allowGoToCatch: true);
        }
        catch (VbaExitControlException ex) when (ex.Kind is VbaExitKind.Sub or VbaExitKind.Function or VbaExitKind.Property)
        {
        }
    }

    private void ExecStatementList(List<VbaNode> stmts, bool allowGoToCatch = false)
    {
        var labels = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int idx = 0; idx < stmts.Count; idx++)
        {
            if (stmts[idx] is VbaLabelStmt lbl)
            {
                labels[lbl.Name] = idx;
            }
        }

        int ip = 0;
        int resumeNextIp = 0;

        while (ip < stmts.Count)
        {
            if (++_stepCount > MaxSteps)
            {
                throw new VbaRuntimeException("Execution limit exceeded (possible infinite loop)");
            }

            var stmt = stmts[ip];
            var frame = _callStack.Peek();

            try
            {
                ExecStatement(stmt);
                ip++;
            }
            catch (VbaGoToException gt)
            {
                if (gt.IsResumeNext)
                {
                    frame.InErrorHandler = false;
                    _runtime.Err.Clear();
                    if (resumeNextIp > ip)
                    {
                        ip = resumeNextIp;
                        continue;
                    }

                    ip++;
                    continue;
                }

                if (labels.TryGetValue(gt.Label, out int targetIdx))
                {
                    ip = targetIdx + 1;
                    continue;
                }

                throw;
            }
            catch (VbaExitControlException)
            {
                throw;
            }
            catch (Exception ex) when (allowGoToCatch && frame.ErrorKind != VbaErrorHandlerKind.ResetToDefault)
            {
                if (_runtime.Err.Number == 0) _runtime.Err.Number = 5;
                if (string.IsNullOrEmpty(_runtime.Err.Description)) _runtime.Err.Description = ex.Message;

                if (frame.ErrorKind == VbaErrorHandlerKind.ResumeNext)
                {
                    ip++;
                    continue;
                }

                if (frame.ErrorKind == VbaErrorHandlerKind.GoToLabel &&
                    !frame.InErrorHandler &&
                    labels.TryGetValue(frame.ErrorLabel, out int handlerIdx))
                {
                    frame.InErrorHandler = true;
                    resumeNextIp = ip + 1;
                    ip = handlerIdx + 1;
                    continue;
                }

                throw;
            }
        }
    }

    public object? EvaluateExprPublic(VbaExpr expr) => EvalExpr(expr);
    public void ExecuteStatementPublic(VbaNode stmt) => ExecStatement(stmt);

    private void ExecStatement(VbaNode stmt)
    {
        switch (stmt)
        {
            case VbaLabelStmt:
                break;
            case VbaDimStmt dim:
                ExecDim(dim, isModuleLevel: false);
                break;
            case VbaReDimStmt redim:
                ExecReDim(redim);
                break;
            case VbaConstStmt cStmt:
                ExecConst(cStmt, isModuleLevel: false);
                break;
            case VbaAssignStmt assign:
                ExecAssign(assign);
                break;
            case VbaIfStmt ifStmt:
                ExecIf(ifStmt);
                break;
            case VbaForStmt forStmt:
                ExecFor(forStmt);
                break;
            case VbaForEachStmt feStmt:
                ExecForEach(feStmt);
                break;
            case VbaDoLoopStmt doLoop:
                ExecDoLoop(doLoop);
                break;
            case VbaWithStmt withStmt:
                ExecWith(withStmt);
                break;
            case VbaSelectStmt sel:
                ExecSelectCase(sel);
                break;
            case VbaExitStmt exitStmt:
                throw new VbaExitControlException(exitStmt.Kind);
            case VbaOnErrorStmt onErr:
                ExecOnError(onErr);
                break;
            case VbaGoToStmt goTo:
                throw new VbaGoToException(goTo.Label);
            case VbaResumeStmt resume:
                ExecResume(resume);
                break;
            case VbaEndStmt:
                throw new VbaExitControlException(VbaExitKind.Sub);
            case VbaCallStmt call:
                ExecCall(call);
                break;
            case VbaExprStmt exprStmt:
                ExecExprStmt(exprStmt.Expr);
                break;
        }
    }

    private void ExecExprStmt(VbaExpr expr)
    {
        if (expr is VbaIdentExpr id && _subs.ContainsKey(id.Name))
        {
            ExecuteSub(id.Name);
            return;
        }

        if (expr is VbaMemberExpr mem)
        {
            if (mem.Object is VbaIdentExpr dId &&
                dId.Name.Equals("Debug", StringComparison.OrdinalIgnoreCase) &&
                mem.MemberName.Equals("Print", StringComparison.OrdinalIgnoreCase))
            {
                _runtime.DebugPrint(string.Empty);
                return;
            }

            object? targetObj = EvalExpr(mem.Object);
            InvokeMemberOnObject(targetObj, mem.MemberName, new List<object?>());
            return;
        }

        if (expr is VbaWithMemberExpr wMem)
        {
            if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '.' outside With block");
            InvokeMemberOnObject(_withStack.Peek(), wMem.MemberName, new List<object?>());
            return;
        }

        EvalExpr(expr);
    }

    private void ExecDim(VbaDimStmt dim, bool isModuleLevel)
    {
        var items = dim.Variables.Count > 0
            ? dim.Variables
            : new List<VbaVarDeclItem> { new() { VarName = dim.VarName, TypeName = dim.TypeName } };

        foreach (var item in items)
        {
            object? initial = CreateDefaultForItem(item);
            DeclareVariable(item.VarName, initial, isModuleLevel);
        }
    }

    private object? CreateDefaultForItem(VbaVarDeclItem item)
    {
        if (item.IsArray)
        {
            if (item.Bounds.Count == 0)
            {
                return new VbaArray();
            }

            return new VbaArray(EvaluateBounds(item.Bounds));
        }

        if (item.IsNew)
        {
            return CreateNewObject(item.TypeName);
        }

        if (_types.TryGetValue(item.TypeName, out var typeDecl))
        {
            return new VbaUdtInstance(typeDecl);
        }

        return item.TypeName.ToUpperInvariant() switch
        {
            "INTEGER" or "LONG" or "BYTE" => 0,
            "SINGLE" or "DOUBLE" or "CURRENCY" or "DECIMAL" => 0.0,
            "BOOLEAN" => false,
            "STRING" => string.Empty,
            "COLLECTION" => new VbaCollection(),
            _ => null
        };
    }

    private VbaArray.DimBound[] EvaluateBounds(List<VbaArrayDimBound> bounds)
    {
        var result = new VbaArray.DimBound[bounds.Count];
        for (int i = 0; i < bounds.Count; i++)
        {
            int low = bounds[i].Lower != null ? VbaValueHelper.ToInt(EvalExpr(bounds[i].Lower!)) : _optionBase;
            int up = VbaValueHelper.ToInt(EvalExpr(bounds[i].Upper));
            result[i] = new VbaArray.DimBound(low, up);
        }

        return result;
    }

    private void ExecReDim(VbaReDimStmt redim)
    {
        foreach (var item in redim.Variables)
        {
            var newBounds = EvaluateBounds(item.Bounds);
            if (redim.Preserve && TryGetVariableRaw(item.VarName, out var existing) && existing is VbaArray arr)
            {
                arr.Resize(newBounds, preserve: true);
                continue;
            }

            SetOrDeclareVariable(item.VarName, new VbaArray(newBounds));
        }
    }

    private void ExecConst(VbaConstStmt cStmt, bool isModuleLevel)
    {
        foreach (var item in cStmt.Items)
        {
            object? val = EvalExpr(item.Value);
            _constants[item.Name] = val;
            DeclareVariable(item.Name, val, isModuleLevel);
        }
    }

    private void ExecOnError(VbaOnErrorStmt onErr)
    {
        var frame = _callStack.Peek();
        frame.ErrorKind = onErr.Kind;
        frame.ErrorLabel = onErr.TargetLabel;
        if (onErr.Kind == VbaErrorHandlerKind.ResetToDefault)
        {
            frame.InErrorHandler = false;
            _runtime.Err.Clear();
        }
    }

    private void ExecResume(VbaResumeStmt resume)
    {
        switch (resume.Kind)
        {
            case VbaResumeKind.Next:
                throw new VbaGoToException(string.Empty, isResumeNext: true);
            case VbaResumeKind.Label:
                throw new VbaGoToException(resume.TargetLabel);
            default:
                throw new VbaGoToException(string.Empty, isResumeNext: true);
        }
    }

    private void ExecAssign(VbaAssignStmt assign)
    {
        object? rawVal = EvalExpr(assign.Value);
        if (!assign.IsSet && rawVal is IVbaObject vbaObj && vbaObj is not VbaArray && vbaObj is not VbaUdtInstance)
        {
            // Implicit Let unwrapping when Set is omitted and target expects value
            if (assign.Target is VbaIdentExpr || assign.Target is VbaMemberExpr)
            {
                // Keep object if property is Set-type or var expects object? Only unwrap VbaRange default value cleanly
                if (rawVal is VbaRange)
                {
                    rawVal = vbaObj.GetDefaultValue();
                }
            }
        }

        AssignToTarget(assign.Target, rawVal);
    }

    private void AssignToTarget(VbaExpr target, object? val)
    {
        switch (target)
        {
            case VbaIdentExpr ident:
                if (_propLets.ContainsKey(ident.Name))
                {
                    var prop = _propLets[ident.Name];
                    InvokeProcedure(prop.Decl.Name, prop.Decl.Parameters, prop.Decl.Body, prop.OptionExplicit, false, new[] { val });
                    return;
                }

                if (val is VbaUdtInstance udt)
                {
                    val = udt.Clone();
                }

                AssignVariable(ident.Name, val);
                return;

            case VbaWithMemberExpr wMem:
                if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '.' outside With block");
                SetMemberOnObject(_withStack.Peek(), wMem.MemberName, val);
                return;

            case VbaMemberExpr mem:
                object? obj = EvalExpr(mem.Object);
                SetMemberOnObject(obj, mem.MemberName, val);
                return;

            case VbaCallExpr callExpr:
                AssignIndexedTarget(callExpr.Name, callExpr.Arguments, val);
                return;

            case VbaIndexExpr idxExpr:
                object? targetCol = EvalExpr(idxExpr.Object);
                if (targetCol is VbaArray arr)
                {
                    int[] indices = idxExpr.Indices.Select(e => VbaValueHelper.ToInt(EvalExpr(e))).ToArray();
                    arr.SetValue(val, indices);
                    return;
                }

                if (targetCol is VbaDictionary dict && idxExpr.Indices.Count > 0)
                {
                    dict.SetItem(EvalExpr(idxExpr.Indices[0]), val);
                    return;
                }

                // e.g. ws.Cells(1, 1) = 42 or ws.Range("A1") = 42
                object? indexed = EvalExpr(idxExpr);
                if (indexed is IVbaObject targetObj)
                {
                    targetObj.SetDefaultValue(val);
                    return;
                }

                return;
        }
    }

    private void AssignIndexedTarget(string name, List<VbaExpr> argExprs, object? val)
    {
        if (TryGetVariableRaw(name, out var existing))
        {
            if (existing is VbaArray arr)
            {
                int[] indices = argExprs.Select(e => VbaValueHelper.ToInt(EvalExpr(e))).ToArray();
                arr.SetValue(val, indices);
                return;
            }

            if (existing is VbaDictionary dict && argExprs.Count > 0)
            {
                dict.SetItem(EvalExpr(argExprs[0]), val);
                return;
            }
        }

        // e.g. Range("A1") = 42 or Cells(1, 1) = 42
        object? targetObj = EvalCallExpr(new VbaCallExpr { Name = name, Arguments = argExprs });
        if (targetObj is IVbaObject vbaObj)
        {
            vbaObj.SetDefaultValue(val);
        }
    }

    private static void SetMemberOnObject(object? obj, string memberName, object? val)
    {
        if (obj is IVbaObject vbaObj)
        {
            vbaObj.SetMember(memberName, val);
            return;
        }

        if (obj is SpreadsheetCellModel cell && memberName.Equals("Value", StringComparison.OrdinalIgnoreCase))
        {
            cell.Value = VbaValueHelper.ToStr(val);
        }
    }

    private void ExecIf(VbaIfStmt ifStmt)
    {
        if (VbaValueHelper.ToBool(EvalExpr(ifStmt.Condition)))
        {
            ExecStatementList(ifStmt.ThenBody);
            return;
        }

        foreach (var (cond, body) in ifStmt.ElseIfs)
        {
            if (VbaValueHelper.ToBool(EvalExpr(cond)))
            {
                ExecStatementList(body);
                return;
            }
        }

        if (ifStmt.ElseBody.Count > 0)
        {
            ExecStatementList(ifStmt.ElseBody);
        }
    }

    private void ExecFor(VbaForStmt forStmt)
    {
        double start = VbaValueHelper.ToDouble(EvalExpr(forStmt.StartExpr));
        double end = VbaValueHelper.ToDouble(EvalExpr(forStmt.EndExpr));
        double step = forStmt.StepExpr != null ? VbaValueHelper.ToDouble(EvalExpr(forStmt.StepExpr)) : 1.0;

        for (double i = start; step >= 0 ? i <= end + 1e-12 : i >= end - 1e-12; i += step)
        {
            AssignVariable(forStmt.VarName, i);
            try
            {
                ExecStatementList(forStmt.Body);
            }
            catch (VbaExitControlException ex) when (ex.Kind == VbaExitKind.For)
            {
                break;
            }
        }
    }

    private void ExecForEach(VbaForEachStmt fe)
    {
        object? colObj = EvalExpr(fe.Collection);
        if (colObj is not IEnumerable enumerable || colObj is string)
        {
            return;
        }

        foreach (object? item in enumerable)
        {
            AssignVariable(fe.VarName, item);
            try
            {
                ExecStatementList(fe.Body);
            }
            catch (VbaExitControlException ex) when (ex.Kind == VbaExitKind.For)
            {
                break;
            }
        }
    }

    private void ExecDoLoop(VbaDoLoopStmt doLoop)
    {
        while (true)
        {
            if (++_stepCount > MaxSteps)
            {
                throw new VbaRuntimeException("Execution limit exceeded (possible infinite Do Loop)");
            }

            if (doLoop.IsDoWhile)
            {
                if (doLoop.WhileCondition != null && !VbaValueHelper.ToBool(EvalExpr(doLoop.WhileCondition))) break;
                if (doLoop.UntilCondition != null && VbaValueHelper.ToBool(EvalExpr(doLoop.UntilCondition))) break;
            }

            try
            {
                ExecStatementList(doLoop.Body);
            }
            catch (VbaExitControlException ex) when (ex.Kind == VbaExitKind.Do)
            {
                break;
            }

            if (!doLoop.IsDoWhile)
            {
                if (doLoop.WhileCondition != null && !VbaValueHelper.ToBool(EvalExpr(doLoop.WhileCondition))) break;
                if (doLoop.UntilCondition != null && VbaValueHelper.ToBool(EvalExpr(doLoop.UntilCondition))) break;
            }
        }
    }

    private void ExecWith(VbaWithStmt withStmt)
    {
        object? target = EvalExpr(withStmt.Target);
        _withStack.Push(target);
        try
        {
            ExecStatementList(withStmt.Body);
        }
        finally
        {
            _withStack.Pop();
        }
    }

    private void ExecSelectCase(VbaSelectStmt sel)
    {
        object? testVal = VbaValueHelper.Unwrap(EvalExpr(sel.TestExpr));

        foreach (var arm in sel.Cases)
        {
            if (arm.Conditions.Any(c => MatchCaseCondition(testVal, c)))
            {
                ExecStatementList(arm.Body);
                return;
            }
        }

        if (sel.CaseElseBody != null)
        {
            ExecStatementList(sel.CaseElseBody);
        }
    }

    private bool MatchCaseCondition(object? testVal, VbaCaseCondition cond)
    {
        switch (cond)
        {
            case VbaCaseValueCondition vc:
                return VbaEquals(testVal, VbaValueHelper.Unwrap(EvalExpr(vc.Value)));

            case VbaCaseRangeCondition rc:
            {
                object? low = VbaValueHelper.Unwrap(EvalExpr(rc.Low));
                object? high = VbaValueHelper.Unwrap(EvalExpr(rc.High));
                return CompareValues(testVal, low) >= 0 && CompareValues(testVal, high) <= 0;
            }

            case VbaCaseIsCondition ic:
            {
                object? rhs = VbaValueHelper.Unwrap(EvalExpr(ic.Value));
                int cmp = CompareValues(testVal, rhs);
                return ic.Operator switch
                {
                    "=" => cmp == 0,
                    "<>" => cmp != 0,
                    "<" => cmp < 0,
                    ">" => cmp > 0,
                    "<=" => cmp <= 0,
                    ">=" => cmp >= 0,
                    _ => false
                };
            }
        }

        return false;
    }

    private void ExecCall(VbaCallStmt call)
    {
        // Special-case Debug.Print
        if (call.TargetExpr is VbaMemberExpr dm &&
            dm.Object is VbaIdentExpr dId &&
            dId.Name.Equals("Debug", StringComparison.OrdinalIgnoreCase) &&
            call.Name.Equals("Print", StringComparison.OrdinalIgnoreCase))
        {
            var pArgs = EvaluateArgList(call.Arguments, call.NamedArgs);
            _runtime.DebugPrint(string.Join(" ", pArgs.Select(VbaValueHelper.ToStr)));
            return;
        }

        // Method call on target object (e.g. ws.Range("A1").Copy ws.Range("B1"))
        if (call.TargetExpr != null)
        {
            var args = EvaluateArgList(call.Arguments, call.NamedArgs);
            if (call.TargetExpr is VbaMemberExpr mem)
            {
                object? targetObj = EvalExpr(mem.Object);
                InvokeMemberOnObject(targetObj, mem.MemberName, args);
                return;
            }

            if (call.TargetExpr is VbaWithMemberExpr wMem)
            {
                if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '.' outside With block");
                InvokeMemberOnObject(_withStack.Peek(), wMem.MemberName, args);
                return;
            }
        }

        var argValues = EvaluateArgList(call.Arguments, call.NamedArgs);

        if (_runtime.IsBuiltin(call.Name))
        {
            _runtime.CallBuiltin(call.Name, argValues);
            return;
        }

        if (_subs.TryGetValue(call.Name, out var subEntry))
        {
            InvokeWithByRef(subEntry.Decl.Name, subEntry.Decl.Parameters, subEntry.Decl.Body, subEntry.OptionExplicit, hasReturn: false, call.Arguments, call.NamedArgs, argValues);
            return;
        }

        if (_funcs.TryGetValue(call.Name, out var fnEntry))
        {
            InvokeWithByRef(fnEntry.Decl.Name, fnEntry.Decl.Parameters, fnEntry.Decl.Body, fnEntry.OptionExplicit, hasReturn: true, call.Arguments, call.NamedArgs, argValues);
            return;
        }

        throw new VbaRuntimeException($"Sub or procedure not found: {call.Name}");
    }

    private object? InvokeWithByRef(
        string name,
        List<VbaParamDecl> parameters,
        List<VbaNode> body,
        bool optExplicit,
        bool hasReturn,
        List<VbaExpr> rawArgs,
        List<VbaArgExpr> namedArgs,
        List<object?> evalArgs)
    {
        var aligned = AlignArguments(parameters, rawArgs, namedArgs, evalArgs);
        var frame = new ProcedureFrame(name, optExplicit) { HasByValReturn = hasReturn };
        if (hasReturn)
        {
            frame.Variables[name] = null;
            frame.DeclaredVars.Add(name);
        }

        BindParameters(frame, parameters, aligned);
        _callStack.Push(frame);
        try
        {
            RunProcedureBody(body, frame);
            object? ret = hasReturn && frame.Variables.TryGetValue(name, out var rv) ? rv : null;

            // Pop first so ByRef writes back into caller scope cleanly
            _callStack.Pop();

            for (int i = 0; i < parameters.Count && i < rawArgs.Count; i++)
            {
                if (parameters[i].PassKind == VbaParamPassKind.ByRef &&
                    !parameters[i].IsParamArray &&
                    frame.Variables.TryGetValue(parameters[i].Name, out var updatedVal) &&
                    rawArgs[i] is VbaIdentExpr callerVar &&
                    namedArgs.ElementAtOrDefault(i)?.NamedParam == null)
                {
                    AssignVariable(callerVar.Name, updatedVal);
                }
            }

            return ret;
        }
        catch
        {
            if (_callStack.Count > 0 && ReferenceEquals(_callStack.Peek(), frame))
            {
                _callStack.Pop();
            }

            throw;
        }
    }

    private object?[] AlignArguments(List<VbaParamDecl> parameters, List<VbaExpr> rawArgs, List<VbaArgExpr> namedArgs, List<object?> evalArgs)
    {
        if (namedArgs.Count == 0 || namedArgs.All(a => string.IsNullOrEmpty(a.NamedParam)))
        {
            return evalArgs.ToArray();
        }

        int total = Math.Max(parameters.Count, evalArgs.Count);
        var aligned = new object?[total];
        Array.Fill(aligned, VbaMissingValue.Instance);

        int posIdx = 0;
        for (int i = 0; i < namedArgs.Count; i++)
        {
            var arg = namedArgs[i];
            object? val = i < evalArgs.Count ? evalArgs[i] : VbaMissingValue.Instance;
            if (!string.IsNullOrEmpty(arg.NamedParam))
            {
                int matchIdx = parameters.FindIndex(p => p.Name.Equals(arg.NamedParam, StringComparison.OrdinalIgnoreCase));
                if (matchIdx >= 0) aligned[matchIdx] = val;
            }
            else if (posIdx < aligned.Length)
            {
                aligned[posIdx++] = val;
            }
        }

        return aligned;
    }

    private List<object?> EvaluateArgList(List<VbaExpr> positional, List<VbaArgExpr> named)
    {
        if (named.Count > 0)
        {
            return named.Select(n => n.Value != null ? EvalExpr(n.Value) : VbaMissingValue.Instance).ToList();
        }

        return positional.Select(EvalExpr).ToList();
    }

    private object? EvalExpr(VbaExpr expr)
    {
        switch (expr)
        {
            case VbaLiteralExpr lit:
                return lit.Value;
            case VbaIdentExpr ident:
                return ResolveIdentifier(ident.Name);
            case VbaWithMemberExpr wMem:
                if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '.' outside With block");
                return ResolveMember(_withStack.Peek(), wMem.MemberName);
            case VbaWithBangExpr wBang:
                if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '!' outside With block");
                return InvokeMemberOnObject(_withStack.Peek(), "Item", new List<object?> { wBang.MemberName });
            case VbaNewExpr newExpr:
                return CreateNewObject(newExpr.TypeName);
            case VbaEvaluateExpr evalExpr:
                return _runtime.EvaluateExcelFormula(evalExpr.Expression);
            case VbaBinaryExpr bin:
                return EvalBinary(bin);
            case VbaUnaryExpr un:
                return EvalUnary(un);
            case VbaCallExpr call:
                return EvalCallExpr(call);
            case VbaMemberExpr member:
                return ResolveMember(EvalExpr(member.Object), member.MemberName);
            case VbaIndexExpr index:
                return EvalIndexExpr(index);
            default:
                return null;
        }
    }

    private object? CreateNewObject(string typeName)
    {
        if (_types.TryGetValue(typeName, out var typeDecl))
        {
            return new VbaUdtInstance(typeDecl);
        }

        if (typeName.EndsWith("Dictionary", StringComparison.OrdinalIgnoreCase))
        {
            return new VbaDictionary();
        }

        return new VbaCollection();
    }

    private object? EvalBinary(VbaBinaryExpr bin)
    {
        string op = bin.Operator.ToLowerInvariant();
        if (op == "is")
        {
            object? lObj = EvalExpr(bin.Left);
            object? rObj = EvalExpr(bin.Right);
            return ReferenceEquals(lObj, rObj) || (lObj == null && rObj == null);
        }

        object? left = VbaValueHelper.Unwrap(EvalExpr(bin.Left));
        object? right = VbaValueHelper.Unwrap(EvalExpr(bin.Right));

        return op switch
        {
            "+" => EvalPlus(left, right),
            "-" => VbaValueHelper.ToDouble(left) - VbaValueHelper.ToDouble(right),
            "*" => VbaValueHelper.ToDouble(left) * VbaValueHelper.ToDouble(right),
            "/" => EvalDivide(left, right),
            "\\" => EvalIntDivide(left, right),
            "^" => Math.Pow(VbaValueHelper.ToDouble(left), VbaValueHelper.ToDouble(right)),
            "mod" => EvalMod(left, right),
            "&" => VbaValueHelper.ToStr(left) + VbaValueHelper.ToStr(right),
            "=" => VbaEquals(left, right),
            "<>" => !VbaEquals(left, right),
            "<" => CompareValues(left, right) < 0,
            ">" => CompareValues(left, right) > 0,
            "<=" => CompareValues(left, right) <= 0,
            ">=" => CompareValues(left, right) >= 0,
            "like" => MatchVbaLike(VbaValueHelper.ToStr(left), VbaValueHelper.ToStr(right)),
            "and" => EvalLogicalAnd(left, right),
            "or" => EvalLogicalOr(left, right),
            "xor" => VbaValueHelper.ToBool(left) ^ VbaValueHelper.ToBool(right),
            "eqv" => VbaValueHelper.ToBool(left) == VbaValueHelper.ToBool(right),
            "imp" => !VbaValueHelper.ToBool(left) || VbaValueHelper.ToBool(right),
            _ => null
        };
    }

    private static object EvalPlus(object? left, object? right)
    {
        if (left is string sl && right is string sr && !double.TryParse(sl, out _) && !double.TryParse(sr, out _))
        {
            return sl + sr;
        }

        if (left is DateTime dt) return dt.AddDays(VbaValueHelper.ToDouble(right));
        return VbaValueHelper.ToDouble(left) + VbaValueHelper.ToDouble(right);
    }

    private static double EvalDivide(object? left, object? right)
    {
        double r = VbaValueHelper.ToDouble(right);
        if (Math.Abs(r) < 1e-18) throw new VbaRuntimeException("Division by zero");
        return VbaValueHelper.ToDouble(left) / r;
    }

    private static int EvalIntDivide(object? left, object? right)
    {
        int r = VbaValueHelper.ToInt(right);
        if (r == 0) throw new VbaRuntimeException("Division by zero");
        return VbaValueHelper.ToInt(left) / r;
    }

    private static double EvalMod(object? left, object? right)
    {
        double r = VbaValueHelper.ToDouble(right);
        if (Math.Abs(r) < 1e-18) throw new VbaRuntimeException("Division by zero");
        return VbaValueHelper.ToInt(left) % VbaValueHelper.ToInt(right);
    }

    private static object EvalLogicalAnd(object? left, object? right)
    {
        if (left is (int or long) && right is (int or long))
        {
            return VbaValueHelper.ToInt(left) & VbaValueHelper.ToInt(right);
        }

        return VbaValueHelper.ToBool(left) && VbaValueHelper.ToBool(right);
    }

    private static object EvalLogicalOr(object? left, object? right)
    {
        if (left is (int or long) && right is (int or long))
        {
            return VbaValueHelper.ToInt(left) | VbaValueHelper.ToInt(right);
        }

        return VbaValueHelper.ToBool(left) || VbaValueHelper.ToBool(right);
    }

    private static bool MatchVbaLike(string input, string pattern)
    {
        string regex = "^" + Regex.Escape(pattern)
            .Replace(@"\*", ".*")
            .Replace(@"\?", ".")
            .Replace(@"\#", @"\d") + "$";
        return Regex.IsMatch(input, regex, RegexOptions.Singleline);
    }

    private object? EvalUnary(VbaUnaryExpr un)
    {
        object? val = VbaValueHelper.Unwrap(EvalExpr(un.Operand));
        return un.Operator.ToLowerInvariant() switch
        {
            "-" => -VbaValueHelper.ToDouble(val),
            "not" => val is int or long ? ~VbaValueHelper.ToInt(val) : !VbaValueHelper.ToBool(val),
            _ => val
        };
    }

    private object? EvalCallExpr(VbaCallExpr call)
    {
        var args = EvaluateArgList(call.Arguments, call.NamedArgs);

        // If identifier is an array or collection/dictionary variable, treat as indexing!
        if (TryGetVariableRaw(call.Name, out var varObj))
        {
            if (varObj is VbaArray arr)
            {
                return arr.GetValue(args.Select(VbaValueHelper.ToInt).ToArray());
            }

            if (varObj is VbaCollection col && args.Count > 0)
            {
                return col.Item(args[0]);
            }

            if (varObj is VbaDictionary dict && args.Count > 0)
            {
                return dict.InvokeMethod("Item", new List<object?> { args[0] });
            }
        }

        // Excel & Office top-level collections / methods
        switch (call.Name.ToUpperInvariant())
        {
            case "RANGE":
                return args.Count >= 2 ? _runtime.GetRangeFromArgs(args[0], args[1]) : _runtime.GetRange(args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : "A1");
            case "CELLS":
                if (args.Count >= 2) return _runtime.GetCells(VbaValueHelper.ToInt(args[0]), VbaValueHelper.ToInt(args[1]));
                return _runtime.GetAllCellsRange();
            case "SHEETS":
            case "WORKSHEETS":
                return _runtime.Workbook != null && args.Count > 0
                    ? new VbaWorksheetCollection(_runtime, _runtime.Workbook).GetItem(args[0])
                    : null;
            case "WORKBOOKS":
                return _runtime.Workbook != null ? new VbaWorkbook(_runtime, _runtime.Workbook) : null;
            case "EVALUATE":
                return args.Count > 0 ? _runtime.EvaluateExcelFormula(VbaValueHelper.ToStr(args[0])) : null;
        }

        if (_runtime.IsBuiltin(call.Name))
        {
            return _runtime.CallBuiltin(call.Name, args);
        }

        if (_funcs.TryGetValue(call.Name, out var fnEntry))
        {
            return InvokeWithByRef(fnEntry.Decl.Name, fnEntry.Decl.Parameters, fnEntry.Decl.Body, fnEntry.OptionExplicit, true, call.Arguments, call.NamedArgs, args);
        }

        if (_propGets.TryGetValue(call.Name, out var propEntry))
        {
            return InvokeWithByRef(propEntry.Decl.Name, propEntry.Decl.Parameters, propEntry.Decl.Body, propEntry.OptionExplicit, true, call.Arguments, call.NamedArgs, args);
        }

        if (_subs.TryGetValue(call.Name, out var subEntry))
        {
            return InvokeWithByRef(subEntry.Decl.Name, subEntry.Decl.Parameters, subEntry.Decl.Body, subEntry.OptionExplicit, false, call.Arguments, call.NamedArgs, args);
        }

        throw new VbaRuntimeException($"Function or Sub not defined: {call.Name}");
    }

    private object? ResolveMember(object? obj, string memberName)
    {
        if (obj is IVbaObject vbaObj)
        {
            return vbaObj.GetMember(memberName);
        }

        if (obj is SpreadsheetCellModel cell && memberName.Equals("Value", StringComparison.OrdinalIgnoreCase))
        {
            return double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double n) ? (object)n : cell.Value;
        }

        throw new VbaRuntimeException($"Object required or unknown member '.{memberName}'");
    }

    private object? EvalIndexExpr(VbaIndexExpr index)
    {
        var args = EvaluateArgList(index.Indices, index.NamedArgs);

        // Method invocation: obj.Method(args)
        if (index.Object is VbaMemberExpr mem)
        {
            object? target = EvalExpr(mem.Object);
            return InvokeMemberOnObject(target, mem.MemberName, args);
        }

        if (index.Object is VbaWithMemberExpr wMem)
        {
            if (_withStack.Count == 0) throw new VbaRuntimeException("Invalid '.' outside With block");
            return InvokeMemberOnObject(_withStack.Peek(), wMem.MemberName, args);
        }

        object? colObj = EvalExpr(index.Object);
        if (colObj is VbaArray arr)
        {
            return arr.GetValue(args.Select(VbaValueHelper.ToInt).ToArray());
        }

        if (colObj is IVbaObject vbaObj)
        {
            return vbaObj.InvokeMethod("Item", args);
        }

        throw new VbaRuntimeException("Subscript or method call not supported on target");
    }

    private static object? InvokeMemberOnObject(object? obj, string memberName, List<object?> args)
    {
        if (obj is IVbaObject vbaObj)
        {
            return vbaObj.InvokeMethod(memberName, args);
        }

        throw new VbaRuntimeException($"Object does not support method '{memberName}'");
    }

    private object? ResolveIdentifier(string name)
    {
        if (_constants.TryGetValue(name, out var cVal)) return cVal;
        if (VbaBuiltins.Constants.TryGetValue(name, out var stdConst)) return stdConst;

        if (TryGetVariableRaw(name, out var varVal)) return varVal;

        // OM roots & zero-arg builtin functions
        switch (name.ToUpperInvariant())
        {
            case "APPLICATION":
            case "EXCEL":
                return _runtime.Application;
            case "ERR":
                return _runtime.Err;
            case "THISWORKBOOK":
            case "ACTIVEWORKBOOK":
                return _runtime.Workbook != null ? new VbaWorkbook(_runtime, _runtime.Workbook) : null;
            case "ACTIVESHEET":
                return _runtime.Workbook != null ? new VbaWorksheet(_runtime, _runtime.Workbook.ActiveSheet) : null;
            case "SHEETS":
            case "WORKSHEETS":
                return _runtime.Workbook != null ? new VbaWorksheetCollection(_runtime, _runtime.Workbook) : null;
            case "WORKSHEETFUNCTION":
                return _runtime.Application.WorksheetFunction;
            case "CELLS":
                return _runtime.GetAllCellsRange();
            case "SELECTION":
            case "ACTIVECELL":
                return _runtime.GetActiveRange();
            case "ACTIVEDOCUMENT":
                return _runtime.WordDocument != null ? new VbaWordDocument(_runtime.WordDocument) : null;
            case "ACTIVEPRESENTATION":
                return _runtime.Presentation != null ? new VbaPresentation(_runtime.Presentation) : null;
            case "SLIDES":
                return _runtime.Presentation != null ? new VbaSlides(_runtime.Presentation) : null;
            case "DEBUG":
                return null;
        }

        if (_funcs.ContainsKey(name) || _propGets.ContainsKey(name))
        {
            return ExecuteFunction(name);
        }

        if (_runtime.IsBuiltin(name))
        {
            return _runtime.CallBuiltin(name, new List<object?>());
        }

        var top = _callStack.Peek();
        if (top.OptionExplicit || _moduleOptionExplicit)
        {
            throw new VbaRuntimeException($"Variable not defined: {name}");
        }

        return null;
    }

    private bool TryGetVariableRaw(string name, out object? value)
    {
        foreach (var frame in _callStack)
        {
            if (frame.Variables.TryGetValue(name, out value))
            {
                return true;
            }
        }

        if (_globals.TryGetValue(name, out value))
        {
            return true;
        }

        value = null;
        return false;
    }

    private void DeclareVariable(string name, object? initialValue, bool isModuleLevel)
    {
        if (isModuleLevel || _callStack.Count <= 1)
        {
            _declaredGlobals.Add(name);
            _globals[name] = initialValue;
            return;
        }

        var top = _callStack.Peek();
        top.DeclaredVars.Add(name);
        top.Variables[name] = initialValue;
    }

    private void AssignVariable(string name, object? value)
    {
        var top = _callStack.Peek();
        if (top.Variables.ContainsKey(name))
        {
            top.Variables[name] = value;
            return;
        }

        if (_globals.ContainsKey(name))
        {
            _globals[name] = value;
            return;
        }

        if ((top.OptionExplicit || _moduleOptionExplicit) && !top.DeclaredVars.Contains(name) && !_declaredGlobals.Contains(name))
        {
            throw new VbaRuntimeException($"Variable not defined: {name}");
        }

        if (_callStack.Count <= 1)
        {
            _globals[name] = value;
        }
        else
        {
            top.Variables[name] = value;
        }
    }

    private void SetOrDeclareVariable(string name, object? value)
    {
        var top = _callStack.Peek();
        if (_globals.ContainsKey(name) && !top.Variables.ContainsKey(name))
        {
            _globals[name] = value;
            return;
        }

        top.DeclaredVars.Add(name);
        top.Variables[name] = value;
    }

    private static bool VbaEquals(object? a, object? b)
    {
        if (a == null && b == null) return true;
        if (a is bool ba && b is bool bb) return ba == bb;
        if (IsNum(a) && IsNum(b)) return Math.Abs(VbaValueHelper.ToDouble(a) - VbaValueHelper.ToDouble(b)) < 1e-12;
        if ((IsNum(a) || a == null) && (IsNum(b) || b == null)) return Math.Abs(VbaValueHelper.ToDouble(a) - VbaValueHelper.ToDouble(b)) < 1e-12;
        return string.Equals(VbaValueHelper.ToStr(a), VbaValueHelper.ToStr(b), StringComparison.Ordinal);
    }

    private static int CompareValues(object? a, object? b)
    {
        if (IsNum(a) || IsNum(b))
        {
            return VbaValueHelper.ToDouble(a).CompareTo(VbaValueHelper.ToDouble(b));
        }

        return string.Compare(VbaValueHelper.ToStr(a), VbaValueHelper.ToStr(b), StringComparison.Ordinal);
    }

    private static bool IsNum(object? v) => v is int or long or double or float or decimal;
}
