using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Excel.Formula;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.Core.VBA;

public interface IVbaObject
{
    object? GetMember(string name);
    void SetMember(string name, object? value);
    object? InvokeMethod(string name, List<object?> args);
    object? GetDefaultValue();
    void SetDefaultValue(object? value);
}

public static class VbaValueHelper
{
    public static double ToDouble(object? val)
    {
        val = Unwrap(val);
        if (val == null || val == DBNull.Value || val is VbaMissingValue) return 0.0;
        if (val is double d) return d;
        if (val is float f) return f;
        if (val is int i) return i;
        if (val is long l) return l;
        if (val is decimal dec) return (double)dec;
        if (val is bool b) return b ? -1.0 : 0.0;
        if (val is DateTime dt) return dt.ToOADate();
        if (double.TryParse(val.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double parsed)) return parsed;
        if (double.TryParse(val.ToString(), NumberStyles.Any, CultureInfo.CurrentCulture, out double local)) return local;
        return 0.0;
    }

    public static int ToInt(object? val) => (int)Math.Truncate(ToDouble(val));

    public static bool ToBool(object? val)
    {
        val = Unwrap(val);
        if (val == null || val == DBNull.Value || val is VbaMissingValue) return false;
        if (val is bool b) return b;
        if (val is int i) return i != 0;
        if (val is long l) return l != 0;
        if (val is double d) return Math.Abs(d) > 1e-15;
        if (val is string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            if (bool.TryParse(s, out bool pb)) return pb;
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double pd)) return pd != 0;
            return true;
        }

        return true;
    }

    public static string ToStr(object? val)
    {
        val = Unwrap(val);
        if (val == null || val == DBNull.Value || val is VbaMissingValue) return string.Empty;
        if (val is DateTime dt) return dt.TimeOfDay == TimeSpan.Zero ? dt.ToString("yyyy/MM/dd") : dt.ToString("yyyy/MM/dd HH:mm:ss");
        if (val is double d)
        {
            if (Math.Abs(d - Math.Round(d)) < 1e-12 && Math.Abs(d) < 1e15)
            {
                return ((long)Math.Round(d)).ToString(CultureInfo.InvariantCulture);
            }

            return d.ToString(CultureInfo.InvariantCulture);
        }

        return val.ToString() ?? string.Empty;
    }

    public static object? Unwrap(object? val)
    {
        while (val is IVbaObject vbaObj)
        {
            object? next = vbaObj.GetDefaultValue();
            if (ReferenceEquals(next, val))
            {
                break;
            }

            val = next;
        }

        return val;
    }

    public static string ColorRefToHex(int colorRef)
    {
        int r = colorRef & 0xFF;
        int g = (colorRef >> 8) & 0xFF;
        int b = (colorRef >> 16) & 0xFF;
        return $"{r:X2}{g:X2}{b:X2}";
    }

    public static int HexToColorRef(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex)) return 0;
        string clean = hex.TrimStart('#');
        if (clean.Length == 8) clean = clean.Substring(2);
        if (clean.Length != 6) return 0;
        if (!int.TryParse(clean.Substring(0, 2), NumberStyles.HexNumber, null, out int r)) r = 0;
        if (!int.TryParse(clean.Substring(2, 2), NumberStyles.HexNumber, null, out int g)) g = 0;
        if (!int.TryParse(clean.Substring(4, 2), NumberStyles.HexNumber, null, out int b)) b = 0;
        return r | (g << 8) | (b << 16);
    }

    public static string ColorIndexToHex(int index) => index switch
    {
        1 => "000000",
        2 => "FFFFFF",
        3 => "FF0000",
        4 => "00FF00",
        5 => "0000FF",
        6 => "FFFF00",
        7 => "FF00FF",
        8 => "00FFFF",
        15 => "C0C0C0",
        16 => "808080",
        _ => string.Empty
    };
}

public sealed class VbaArray : IVbaObject, IEnumerable<object?>
{
    public readonly struct DimBound
    {
        public int Lower { get; }
        public int Upper { get; }
        public int Length => Math.Max(0, Upper - Lower + 1);

        public DimBound(int lower, int upper)
        {
            Lower = lower;
            Upper = upper;
        }
    }

    private DimBound[] _bounds;
    private object?[] _data;

    public int Rank => _bounds.Length;
    public bool IsAllocated => _bounds.Length > 0;

    public VbaArray()
    {
        _bounds = Array.Empty<DimBound>();
        _data = Array.Empty<object?>();
    }

    public VbaArray(params DimBound[] bounds)
    {
        _bounds = bounds;
        int total = 1;
        foreach (var b in bounds)
        {
            total *= Math.Max(0, b.Length);
        }

        _data = new object?[total];
    }

    public static VbaArray From1D(IReadOnlyList<object?> items, int lowerBound = 0)
    {
        var arr = new VbaArray(new DimBound(lowerBound, lowerBound + items.Count - 1));
        for (int i = 0; i < items.Count; i++)
        {
            arr._data[i] = items[i];
        }

        return arr;
    }

    public int GetLBound(int dim = 1)
    {
        if (dim < 1 || dim > _bounds.Length) throw new VbaRuntimeException("Subscript out of range");
        return _bounds[dim - 1].Lower;
    }

    public int GetUBound(int dim = 1)
    {
        if (dim < 1 || dim > _bounds.Length) throw new VbaRuntimeException("Subscript out of range");
        return _bounds[dim - 1].Upper;
    }

    private int ComputeFlatIndex(IReadOnlyList<int> indices)
    {
        if (indices.Count != _bounds.Length)
        {
            throw new VbaRuntimeException($"Wrong number of dimensions (expected {_bounds.Length}, got {indices.Count})");
        }

        int flat = 0;
        int stride = 1;
        for (int d = _bounds.Length - 1; d >= 0; d--)
        {
            int idx = indices[d];
            if (idx < _bounds[d].Lower || idx > _bounds[d].Upper)
            {
                throw new VbaRuntimeException($"Subscript out of range: {idx}");
            }

            flat += (idx - _bounds[d].Lower) * stride;
            stride *= _bounds[d].Length;
        }

        return flat;
    }

    public object? GetValue(params int[] indices) => _data[ComputeFlatIndex(indices)];
    public void SetValue(object? val, params int[] indices) => _data[ComputeFlatIndex(indices)] = val;

    public void Resize(DimBound[] newBounds, bool preserve)
    {
        var oldBounds = _bounds;
        var oldData = _data;
        _bounds = newBounds;

        int total = 1;
        foreach (var b in newBounds)
        {
            total *= Math.Max(0, b.Length);
        }

        _data = new object?[total];
        if (!preserve || oldBounds.Length != newBounds.Length || oldData.Length == 0)
        {
            return;
        }

        if (newBounds.Length == 1)
        {
            int minL = Math.Max(oldBounds[0].Lower, newBounds[0].Lower);
            int maxU = Math.Min(oldBounds[0].Upper, newBounds[0].Upper);
            for (int i = minL; i <= maxU; i++)
            {
                _data[i - newBounds[0].Lower] = oldData[i - oldBounds[0].Lower];
            }
            return;
        }

        if (newBounds.Length == 2)
        {
            int rMin = Math.Max(oldBounds[0].Lower, newBounds[0].Lower);
            int rMax = Math.Min(oldBounds[0].Upper, newBounds[0].Upper);
            int cMin = Math.Max(oldBounds[1].Lower, newBounds[1].Lower);
            int cMax = Math.Min(oldBounds[1].Upper, newBounds[1].Upper);
            for (int r = rMin; r <= rMax; r++)
            {
                for (int c = cMin; c <= cMax; c++)
                {
                    int oldFlat = (r - oldBounds[0].Lower) * oldBounds[1].Length + (c - oldBounds[1].Lower);
                    SetValue(oldData[oldFlat], r, c);
                }
            }
        }
    }

    public object? GetMember(string name) => throw new VbaRuntimeException($"Member '{name}' not supported on Array");
    public void SetMember(string name, object? value) => throw new VbaRuntimeException($"Member '{name}' not supported on Array");

    public object? InvokeMethod(string name, List<object?> args) => throw new VbaRuntimeException($"Method '{name}' not supported on Array");
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) => throw new VbaRuntimeException("Cannot assign directly to array");

    public IEnumerator<object?> GetEnumerator() => ((IEnumerable<object?>)_data).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => _data.GetEnumerator();
}

public sealed class VbaUdtInstance : IVbaObject
{
    public string TypeName { get; }
    private readonly Dictionary<string, object?> _fields = new(StringComparer.OrdinalIgnoreCase);

    public VbaUdtInstance(VbaTypeDecl decl)
    {
        TypeName = decl.Name;
        foreach (var (fieldName, _) in decl.Fields)
        {
            _fields[fieldName] = null;
        }
    }

    private VbaUdtInstance(string typeName, Dictionary<string, object?> fields)
    {
        TypeName = typeName;
        _fields = new Dictionary<string, object?>(fields, StringComparer.OrdinalIgnoreCase);
    }

    public VbaUdtInstance Clone() => new(TypeName, _fields);
    public object? GetMember(string name) => _fields.TryGetValue(name, out var val) ? val : null;
    public void SetMember(string name, object? value) => _fields[name] = value;
    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaCollection : IVbaObject, IEnumerable<object?>
{
    private readonly List<object?> _items = new();
    private readonly Dictionary<string, int> _keys = new(StringComparer.OrdinalIgnoreCase);

    public int Count => _items.Count;

    public void Add(object? item, string? key = null, int? before = null, int? after = null)
    {
        if (!string.IsNullOrEmpty(key) && _keys.ContainsKey(key))
        {
            throw new VbaRuntimeException("This key is already associated with an element of this collection");
        }

        int insertAt = _items.Count;
        if (before.HasValue)
        {
            insertAt = Math.Clamp(before.Value - 1, 0, _items.Count);
        }
        else if (after.HasValue)
        {
            insertAt = Math.Clamp(after.Value, 0, _items.Count);
        }

        _items.Insert(insertAt, item);
        RebuildKeyIndices(key, insertAt);
    }

    private void RebuildKeyIndices(string? newKey, int insertedIdx)
    {
        if (insertedIdx < _items.Count - 1)
        {
            foreach (var k in _keys.Keys.ToList())
            {
                if (_keys[k] >= insertedIdx) _keys[k]++;
            }
        }

        if (!string.IsNullOrEmpty(newKey))
        {
            _keys[newKey] = insertedIdx;
        }
    }

    public object? Item(object? indexOrKey)
    {
        int idx = ResolveIndex(indexOrKey);
        return _items[idx];
    }

    public void Remove(object? indexOrKey)
    {
        int idx = ResolveIndex(indexOrKey);
        _items.RemoveAt(idx);
        string? removeKey = _keys.FirstOrDefault(kv => kv.Value == idx).Key;
        if (removeKey != null) _keys.Remove(removeKey);

        foreach (var k in _keys.Keys.ToList())
        {
            if (_keys[k] > idx) _keys[k]--;
        }
    }

    private int ResolveIndex(object? indexOrKey)
    {
        object? unwrapped = VbaValueHelper.Unwrap(indexOrKey);
        if (unwrapped is string s && _keys.TryGetValue(s, out int kIdx))
        {
            return kIdx;
        }

        int oneBased = VbaValueHelper.ToInt(unwrapped);
        if (oneBased >= 1 && oneBased <= _items.Count)
        {
            return oneBased - 1;
        }

        throw new VbaRuntimeException($"Collection subscript out of range: {unwrapped}");
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "COUNT" => Count,
        _ => throw new VbaRuntimeException($"Unknown Collection member: {name}")
    };

    public void SetMember(string name, object? value) => throw new VbaRuntimeException($"Cannot set Collection.{name}");

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "ADD":
            {
                object? item = args.Count > 0 && args[0] is not VbaMissingValue ? args[0] : null;
                string? key = args.Count > 1 && args[1] is not VbaMissingValue ? VbaValueHelper.ToStr(args[1]) : null;
                int? before = args.Count > 2 && args[2] is not VbaMissingValue ? VbaValueHelper.ToInt(args[2]) : null;
                int? after = args.Count > 3 && args[3] is not VbaMissingValue ? VbaValueHelper.ToInt(args[3]) : null;
                Add(item, key, before, after);
                return null;
            }
            case "REMOVE":
                if (args.Count > 0) Remove(args[0]);
                return null;
            case "ITEM":
                return args.Count > 0 ? Item(args[0]) : null;
            case "CLEAR":
                _items.Clear();
                _keys.Clear();
                return null;
            default:
                throw new VbaRuntimeException($"Unknown Collection method: {name}");
        }
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<object?> GetEnumerator() => _items.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => _items.GetEnumerator();
}

public sealed class VbaDictionary : IVbaObject, IEnumerable<object?>
{
    private readonly List<object> _order = new();
    private Dictionary<object, object?> _map = new();
    private int _compareMode;

    public int Count => _map.Count;

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "COUNT" => _map.Count,
        "COMPAREMODE" => _compareMode,
        "KEYS" => InvokeMethod("Keys", new List<object?>()),
        "ITEMS" => InvokeMethod("Items", new List<object?>()),
        _ => throw new VbaRuntimeException($"Unknown Dictionary member: {name}")
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("CompareMode", StringComparison.OrdinalIgnoreCase))
        {
            _compareMode = VbaValueHelper.ToInt(value);
            var comparer = _compareMode == 1 ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;
            var newMap = new Dictionary<object, object?>(new KeyObjComparer(comparer));
            foreach (var kv in _map) newMap[kv.Key] = kv.Value;
            _map = newMap;
            return;
        }

        throw new VbaRuntimeException($"Cannot set Dictionary.{name}");
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "ADD":
            {
                object key = NormalizeKey(args.Count > 0 ? args[0] : string.Empty);
                object? item = args.Count > 1 ? args[1] : null;
                if (_map.ContainsKey(key)) throw new VbaRuntimeException("This key is already associated with an element of this dictionary");
                _map[key] = item;
                _order.Add(key);
                return null;
            }
            case "EXISTS":
            {
                object key = NormalizeKey(args.Count > 0 ? args[0] : string.Empty);
                return _map.ContainsKey(key);
            }
            case "ITEM":
            {
                object key = NormalizeKey(args.Count > 0 ? args[0] : string.Empty);
                return _map.TryGetValue(key, out var val) ? val : null;
            }
            case "REMOVE":
            {
                object key = NormalizeKey(args.Count > 0 ? args[0] : string.Empty);
                if (_map.Remove(key)) _order.Remove(key);
                return null;
            }
            case "REMOVEALL":
                _map.Clear();
                _order.Clear();
                return null;
            case "KEYS":
                return VbaArray.From1D(_order.Cast<object?>().ToList(), 0);
            case "ITEMS":
                return VbaArray.From1D(_order.Select(k => _map[k]).ToList(), 0);
            default:
                throw new VbaRuntimeException($"Unknown Dictionary method: {name}");
        }
    }

    public void SetItem(object? rawKey, object? val)
    {
        object key = NormalizeKey(rawKey);
        if (!_map.ContainsKey(key))
        {
            _order.Add(key);
        }

        _map[key] = val;
    }

    private static object NormalizeKey(object? key) => VbaValueHelper.Unwrap(key) ?? string.Empty;

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<object?> GetEnumerator() => _order.Cast<object?>().GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => _order.GetEnumerator();

    private sealed class KeyObjComparer : IEqualityComparer<object>
    {
        private readonly StringComparer _strCmp;
        public KeyObjComparer(StringComparer strCmp) => _strCmp = strCmp;

        public new bool Equals(object? x, object? y)
        {
            if (x is string sx && y is string sy) return _strCmp.Equals(sx, sy);
            return object.Equals(x, y);
        }

        public int GetHashCode(object obj)
        {
            return obj is string s ? _strCmp.GetHashCode(s) : obj.GetHashCode();
        }
    }
}

public sealed class VbaErrObject : IVbaObject
{
    public int Number { get; set; }
    public string Description { get; set; } = string.Empty;
    public string Source { get; set; } = string.Empty;

    public void Clear()
    {
        Number = 0;
        Description = string.Empty;
        Source = string.Empty;
    }

    public void Raise(int number, string? source = null, string? description = null)
    {
        Number = number == 0 ? 5 : number;
        Source = source ?? "KanoAyuOffice VBA";
        Description = description ?? $"Run-time error '{Number}'";
        throw new VbaRuntimeException(Description);
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "NUMBER" => Number,
        "DESCRIPTION" => Description,
        "SOURCE" => Source,
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "NUMBER": Number = VbaValueHelper.ToInt(value); break;
            case "DESCRIPTION": Description = VbaValueHelper.ToStr(value); break;
            case "SOURCE": Source = VbaValueHelper.ToStr(value); break;
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "CLEAR":
                Clear();
                return null;
            case "RAISE":
                int num = args.Count > 0 ? VbaValueHelper.ToInt(args[0]) : 5;
                string? src = args.Count > 1 && args[1] is not VbaMissingValue ? VbaValueHelper.ToStr(args[1]) : null;
                string? desc = args.Count > 2 && args[2] is not VbaMissingValue ? VbaValueHelper.ToStr(args[2]) : null;
                Raise(num, src, desc);
                return null;
            default:
                return null;
        }
    }

    public object? GetDefaultValue() => Number;
    public void SetDefaultValue(object? value) => Number = VbaValueHelper.ToInt(value);
}

// =========================================================================
// Excel Object Model
// =========================================================================

public sealed class VbaApplication : IVbaObject
{
    private readonly VbaRuntime _runtime;
    public bool ScreenUpdating { get; set; } = true;
    public bool DisplayAlerts { get; set; } = true;
    public string StatusBar { get; set; } = string.Empty;
    public bool CutCopyMode { get; set; }
    public int Calculation { get; set; } = -4105; // xlCalculationAutomatic
    public VbaWorksheetFunction WorksheetFunction { get; }

    public VbaApplication(VbaRuntime runtime)
    {
        _runtime = runtime;
        WorksheetFunction = new VbaWorksheetFunction(runtime);
    }

    public object? GetMember(string name)
    {
        var wb = _runtime.Workbook;
        return name.ToUpperInvariant() switch
        {
            "ACTIVEWORKBOOK" or "THISWORKBOOK" => wb != null ? new VbaWorkbook(_runtime, wb) : null,
            "WORKBOOKS" => wb != null ? new VbaWorkbookCollection(_runtime, wb) : null,
            "ACTIVESHEET" => wb != null ? new VbaWorksheet(_runtime, wb.ActiveSheet) : null,
            "SHEETS" or "WORKSHEETS" => wb != null ? new VbaWorksheetCollection(_runtime, wb) : null,
            "WORKSHEETFUNCTION" => WorksheetFunction,
            "SELECTION" or "ACTIVECELL" => _runtime.GetActiveRange(),
            "SCREENUPDATING" => ScreenUpdating,
            "DISPLAYALERTS" => DisplayAlerts,
            "STATUSBAR" => StatusBar,
            "CUTCOPYMODE" => CutCopyMode,
            "CALCULATION" => Calculation,
            "NAME" => "Microsoft Excel (KanoAyuOffice)",
            "VERSION" => "16.0",
            _ => throw new VbaRuntimeException($"Unknown Application member: {name}")
        };
    }

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "SCREENUPDATING": ScreenUpdating = VbaValueHelper.ToBool(value); break;
            case "DISPLAYALERTS": DisplayAlerts = VbaValueHelper.ToBool(value); break;
            case "STATUSBAR": StatusBar = VbaValueHelper.ToStr(value); break;
            case "CUTCOPYMODE": CutCopyMode = VbaValueHelper.ToBool(value); break;
            case "CALCULATION": Calculation = VbaValueHelper.ToInt(value); break;
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "RANGE":
                return args.Count >= 2 ? _runtime.GetRangeFromArgs(args[0], args[1]) : _runtime.GetRange(args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : "A1");
            case "CELLS":
                if (args.Count >= 2) return _runtime.GetCells(VbaValueHelper.ToInt(args[0]), VbaValueHelper.ToInt(args[1]));
                return _runtime.GetAllCellsRange();
            case "EVALUATE":
                return args.Count > 0 ? _runtime.EvaluateExcelFormula(VbaValueHelper.ToStr(args[0])) : null;
            case "CALCULATE":
                if (_runtime.Workbook != null) FormulaEvaluator.RecalculateWorkbook(_runtime.Workbook);
                return null;
            case "WAIT":
                return null;
            default:
                throw new VbaRuntimeException($"Unknown Application method: {name}");
        }
    }

    public object? GetDefaultValue() => "Microsoft Excel";
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWorksheetFunction : IVbaObject
{
    private readonly VbaRuntime _runtime;
    public VbaWorksheetFunction(VbaRuntime runtime) => _runtime = runtime;

    public object? GetMember(string name) => InvokeMethod(name, new List<object?>());
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        var wb = _runtime.Workbook ?? new SpreadsheetWorkbookModel();
        var sheet = wb.ActiveSheet;
        var ctx = new FormulaContext(sheet, wb) { ForceRecalcReferencedCells = true };

        var fArgs = new List<FormulaValue>(args.Count);
        foreach (object? arg in args)
        {
            fArgs.Add(ConvertToFormulaValue(arg, sheet));
        }

        var result = FunctionRegistry.InvokeByName(name, fArgs, ctx);
        return ConvertFromFormulaValue(result);
    }

    private static FormulaValue ConvertToFormulaValue(object? arg, SpreadsheetWorksheetModel activeSheet)
    {
        if (arg == null || arg is VbaMissingValue) return FormulaValue.Omitted;
        if (arg is VbaRange rng)
        {
            var refRange = new FormulaRangeAddress(rng.Sheet.Name, null, rng.StartRow, rng.StartCol, rng.EndRow, rng.EndCol);
            return FormulaValue.FromRange(refRange);
        }

        if (arg is VbaArray arr && arr.Rank == 1)
        {
            int lb = arr.GetLBound(1);
            int ub = arr.GetUBound(1);
            var grid = new FormulaValue[1, ub - lb + 1];
            for (int c = lb; c <= ub; c++)
            {
                grid[0, c - lb] = FormulaValue.ParseCellRaw(VbaValueHelper.ToStr(arr.GetValue(c)));
            }

            return FormulaValue.FromArray(grid);
        }

        if (arg is VbaArray arr2 && arr2.Rank == 2)
        {
            int r0 = arr2.GetLBound(1), r1 = arr2.GetUBound(1);
            int c0 = arr2.GetLBound(2), c1 = arr2.GetUBound(2);
            var grid = new FormulaValue[r1 - r0 + 1, c1 - c0 + 1];
            for (int r = r0; r <= r1; r++)
            {
                for (int c = c0; c <= c1; c++)
                {
                    grid[r - r0, c - c0] = FormulaValue.ParseCellRaw(VbaValueHelper.ToStr(arr2.GetValue(r, c)));
                }
            }

            return FormulaValue.FromArray(grid);
        }

        if (arg is bool b) return FormulaValue.FromBool(b);
        if (arg is int i) return FormulaValue.FromNumber(i);
        if (arg is long l) return FormulaValue.FromNumber(l);
        if (arg is double d) return FormulaValue.FromNumber(d);
        return FormulaValue.FromText(VbaValueHelper.ToStr(arg));
    }

    private static object? ConvertFromFormulaValue(FormulaValue val)
    {
        if (val.Kind == FormulaValueKind.Error)
        {
            throw new VbaRuntimeException($"WorksheetFunction.{val.ErrorKind} error");
        }

        if (val.Kind == FormulaValueKind.Number) return val.NumberValue;
        if (val.Kind == FormulaValueKind.Bool) return val.BoolValue;
        if (val.Kind == FormulaValueKind.Text) return val.TextValue;
        if (val.Kind == FormulaValueKind.Blank) return null;
        if (val.Kind == FormulaValueKind.Array && val.ArrayValue != null)
        {
            int rows = val.ArrayValue.GetLength(0);
            int cols = val.ArrayValue.GetLength(1);
            var arr = new VbaArray(new VbaArray.DimBound(1, rows), new VbaArray.DimBound(1, cols));
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    arr.SetValue(ConvertFromFormulaValue(val.ArrayValue[r, c]), r + 1, c + 1);
                }
            }

            return arr;
        }

        return val.ToResultString();
    }

    public object? GetDefaultValue() => "WorksheetFunction";
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWorkbookCollection : IVbaObject
{
    private readonly VbaRuntime _runtime;
    private readonly SpreadsheetWorkbookModel _wb;
    public VbaWorkbookCollection(VbaRuntime runtime, SpreadsheetWorkbookModel wb)
    {
        _runtime = runtime;
        _wb = wb;
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "COUNT" => 1,
        "ITEM" => new VbaWorkbook(_runtime, _wb),
        _ => null
    };

    public void SetMember(string name, object? value) { }
    public object? InvokeMethod(string name, List<object?> args) => new VbaWorkbook(_runtime, _wb);
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWorkbook : IVbaObject
{
    private readonly VbaRuntime _runtime;
    public SpreadsheetWorkbookModel Workbook { get; }

    public VbaWorkbook(VbaRuntime runtime, SpreadsheetWorkbookModel wb)
    {
        _runtime = runtime;
        Workbook = wb;
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "NAME" or "FULLNAME" => "Book1.xlsx",
        "SHEETS" or "WORKSHEETS" => new VbaWorksheetCollection(_runtime, Workbook),
        "ACTIVESHEET" => new VbaWorksheet(_runtime, Workbook.ActiveSheet),
        _ => throw new VbaRuntimeException($"Unknown Workbook member: {name}")
    };

    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Sheets", StringComparison.OrdinalIgnoreCase) || name.Equals("Worksheets", StringComparison.OrdinalIgnoreCase))
        {
            var col = new VbaWorksheetCollection(_runtime, Workbook);
            return args.Count > 0 ? col.InvokeMethod("Item", args) : col;
        }

        return null;
    }

    public object? GetDefaultValue() => "Book1.xlsx";
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWorksheetCollection : IVbaObject, IEnumerable<object?>
{
    private readonly VbaRuntime _runtime;
    private readonly SpreadsheetWorkbookModel _wb;

    public VbaWorksheetCollection(VbaRuntime runtime, SpreadsheetWorkbookModel wb)
    {
        _runtime = runtime;
        _wb = wb;
    }

    public VbaWorksheet GetItem(object? indexOrName)
    {
        object? unwrapped = VbaValueHelper.Unwrap(indexOrName);
        if (unwrapped is string sheetName)
        {
            var found = _wb.Worksheets.FirstOrDefault(w => w.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
            if (found != null) return new VbaWorksheet(_runtime, found);
        }

        int idx = VbaValueHelper.ToInt(unwrapped);
        if (idx >= 1 && idx <= _wb.Worksheets.Count)
        {
            return new VbaWorksheet(_runtime, _wb.Worksheets[idx - 1]);
        }

        throw new VbaRuntimeException($"Subscript out of range: sheet '{unwrapped}'");
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "COUNT" => _wb.Worksheets.Count,
        _ => throw new VbaRuntimeException($"Unknown Worksheets member: {name}")
    };

    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "ITEM":
                return args.Count > 0 ? GetItem(args[0]) : null;
            case "ADD":
            {
                string newName = $"Sheet{_wb.Worksheets.Count + 1}";
                var ws = new SpreadsheetWorksheetModel { Name = newName };
                _wb.Worksheets.Add(ws);
                _wb.ActiveSheetIndex = _wb.Worksheets.Count - 1;
                return new VbaWorksheet(_runtime, ws);
            }
            default:
                throw new VbaRuntimeException($"Unknown Worksheets method: {name}");
        }
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<object?> GetEnumerator() => _wb.Worksheets.Select(w => (object?)new VbaWorksheet(_runtime, w)).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaWorksheet : IVbaObject
{
    private readonly VbaRuntime _runtime;
    public SpreadsheetWorksheetModel Sheet { get; }

    public VbaWorksheet(VbaRuntime runtime, SpreadsheetWorksheetModel sheet)
    {
        _runtime = runtime;
        Sheet = sheet;
    }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "NAME" => Sheet.Name,
        "INDEX" => (_runtime.Workbook?.Worksheets.IndexOf(Sheet) ?? 0) + 1,
        "CELLS" => new VbaRange(_runtime, Sheet, 1, 1, Math.Max(1, Sheet.MaxRow), Math.Max(1, Sheet.MaxColumn)),
        "ROWS" => new VbaRange(_runtime, Sheet, 1, 1, Math.Max(1, Sheet.MaxRow), Math.Max(1, Sheet.MaxColumn)),
        "COLUMNS" => new VbaRange(_runtime, Sheet, 1, 1, Math.Max(1, Sheet.MaxRow), Math.Max(1, Sheet.MaxColumn)),
        "USEDRANGE" => ComputeUsedRange(),
        _ => throw new VbaRuntimeException($"Unknown Worksheet member: {name}")
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Name", StringComparison.OrdinalIgnoreCase))
        {
            Sheet.Name = VbaValueHelper.ToStr(value);
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "RANGE":
                return args.Count >= 2
                    ? _runtime.GetRangeFromArgs(args[0], args[1], Sheet)
                    : _runtime.GetRange(args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : "A1", Sheet);
            case "CELLS":
                if (args.Count >= 2)
                {
                    int r = Math.Max(1, VbaValueHelper.ToInt(args[0]));
                    int c = Math.Max(1, VbaValueHelper.ToInt(args[1]));
                    return new VbaRange(_runtime, Sheet, r, c, r, c);
                }

                return new VbaRange(_runtime, Sheet, 1, 1, Math.Max(1, Sheet.MaxRow), Math.Max(1, Sheet.MaxColumn));
            case "ROWS":
                if (args.Count > 0)
                {
                    int r = Math.Max(1, VbaValueHelper.ToInt(args[0]));
                    return new VbaRange(_runtime, Sheet, r, 1, r, Math.Max(1, Sheet.MaxColumn));
                }

                return GetMember("Rows");
            case "COLUMNS":
                if (args.Count > 0)
                {
                    int c = args[0] is string cs ? FormulaEvaluator.ParseCellReference(cs + "1").Col : Math.Max(1, VbaValueHelper.ToInt(args[0]));
                    return new VbaRange(_runtime, Sheet, 1, c, Math.Max(1, Sheet.MaxRow), c);
                }

                return GetMember("Columns");
            case "ACTIVATE":
            case "SELECT":
                if (_runtime.Workbook != null)
                {
                    int idx = _runtime.Workbook.Worksheets.IndexOf(Sheet);
                    if (idx >= 0) _runtime.Workbook.ActiveSheetIndex = idx;
                }
                return null;
            case "DELETE":
                if (_runtime.Workbook != null && _runtime.Workbook.Worksheets.Count > 1)
                {
                    _runtime.Workbook.Worksheets.Remove(Sheet);
                }
                return null;
            default:
                throw new VbaRuntimeException($"Unknown Worksheet method: {name}");
        }
    }

    private VbaRange ComputeUsedRange()
    {
        var nonEmpty = Sheet.Cells.Values.Where(c => !string.IsNullOrEmpty(c.Value) || !string.IsNullOrEmpty(c.Formula)).ToList();
        if (nonEmpty.Count == 0)
        {
            return new VbaRange(_runtime, Sheet, 1, 1, 1, 1);
        }

        int rMin = nonEmpty.Min(c => c.Row);
        int rMax = nonEmpty.Max(c => c.Row);
        int cMin = nonEmpty.Min(c => c.Column);
        int cMax = nonEmpty.Max(c => c.Column);
        return new VbaRange(_runtime, Sheet, rMin, cMin, rMax, cMax);
    }

    public object? GetDefaultValue() => Sheet.Name;
    public void SetDefaultValue(object? value) => Sheet.Name = VbaValueHelper.ToStr(value);
}

public sealed class VbaRange : IVbaObject, IEnumerable<VbaRange>
{
    private readonly VbaRuntime _runtime;
    public SpreadsheetWorksheetModel Sheet { get; }
    public int StartRow { get; }
    public int StartCol { get; }
    public int EndRow { get; }
    public int EndCol { get; }

    public int RowCount => Math.Max(1, EndRow - StartRow + 1);
    public int ColCount => Math.Max(1, EndCol - StartCol + 1);
    public bool IsSingleCell => StartRow == EndRow && StartCol == EndCol;

    public VbaRange(VbaRuntime runtime, SpreadsheetWorksheetModel sheet, int startRow, int startCol, int endRow, int endCol)
    {
        _runtime = runtime;
        Sheet = sheet;
        StartRow = Math.Max(1, Math.Min(startRow, endRow));
        StartCol = Math.Max(1, Math.Min(startCol, endCol));
        EndRow = Math.Max(1, Math.Max(startRow, endRow));
        EndCol = Math.Max(1, Math.Max(startCol, endCol));
    }

    public object? GetValue()
    {
        if (IsSingleCell)
        {
            var cell = Sheet.TryGetCell(StartRow, StartCol);
            if (cell == null || string.IsNullOrEmpty(cell.Value)) return null;
            if (double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double d)) return d;
            if (bool.TryParse(cell.Value, out bool b)) return b;
            return cell.Value;
        }

        var arr = new VbaArray(new VbaArray.DimBound(1, RowCount), new VbaArray.DimBound(1, ColCount));
        for (int r = 0; r < RowCount; r++)
        {
            for (int c = 0; c < ColCount; c++)
            {
                var cell = Sheet.TryGetCell(StartRow + r, StartCol + c);
                object? v = null;
                if (cell != null && !string.IsNullOrEmpty(cell.Value))
                {
                    v = double.TryParse(cell.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double d) ? (object)d : cell.Value;
                }

                arr.SetValue(v, r + 1, c + 1);
            }
        }

        return arr;
    }

    public void SetValue(object? val)
    {
        val = VbaValueHelper.Unwrap(val);
        if (val is VbaArray arr && arr.Rank == 2)
        {
            int r0 = arr.GetLBound(1), r1 = arr.GetUBound(1);
            int c0 = arr.GetLBound(2), c1 = arr.GetUBound(2);
            for (int r = 0; r < RowCount && r0 + r <= r1; r++)
            {
                for (int c = 0; c < ColCount && c0 + c <= c1; c++)
                {
                    WriteSingleCell(StartRow + r, StartCol + c, arr.GetValue(r0 + r, c0 + c));
                }
            }

            return;
        }

        for (int r = StartRow; r <= EndRow; r++)
        {
            for (int c = StartCol; c <= EndCol; c++)
            {
                WriteSingleCell(r, c, val);
            }
        }
    }

    private void WriteSingleCell(int row, int col, object? val)
    {
        string text = VbaValueHelper.ToStr(val);
        if (text.StartsWith('='))
        {
            Sheet.SetCellValue(row, col, string.Empty, text);
            var cell = Sheet.GetCell(row, col);
            cell.Value = FormulaEvaluator.Evaluate(text, Sheet, _runtime.Workbook, row, col);
        }
        else
        {
            Sheet.SetCellValue(row, col, text);
        }

        Sheet.MaxRow = Math.Max(Sheet.MaxRow, row);
        Sheet.MaxColumn = Math.Max(Sheet.MaxColumn, col);
    }

    public object? GetMember(string name)
    {
        switch (name.ToUpperInvariant())
        {
            case "VALUE":
            case "VALUE2":
                return GetValue();
            case "TEXT":
            {
                var cell = Sheet.TryGetCell(StartRow, StartCol);
                return cell == null ? string.Empty : CellFormatter.FormatValue(cell.Value, cell.NumberFormat);
            }
            case "FORMULA":
            {
                var cell = Sheet.TryGetCell(StartRow, StartCol);
                return cell == null ? string.Empty : (!string.IsNullOrEmpty(cell.Formula) ? cell.Formula : cell.Value);
            }
            case "NUMBERFORMAT":
                return Sheet.GetCell(StartRow, StartCol).NumberFormat;
            case "ROW":
                return StartRow;
            case "COLUMN":
                return StartCol;
            case "COUNT":
            case "COUNTLARGE":
                return RowCount * ColCount;
            case "ADDRESS":
            {
                string a1 = FormatAbsAddr(StartRow, StartCol);
                return IsSingleCell ? a1 : $"{a1}:{FormatAbsAddr(EndRow, EndCol)}";
            }
            case "FONT":
                return new VbaRangeFont(this);
            case "INTERIOR":
                return new VbaRangeInterior(this);
            case "BORDERS":
                return new VbaRangeBorders(this);
            case "ROWS":
                return new VbaRangeAxisCollection(this, isRows: true);
            case "COLUMNS":
                return new VbaRangeAxisCollection(this, isRows: false);
            case "ENTIREROW":
                return new VbaRange(_runtime, Sheet, StartRow, 1, EndRow, Math.Max(15, Sheet.MaxColumn));
            case "ENTIRECOLUMN":
                return new VbaRange(_runtime, Sheet, 1, StartCol, Math.Max(50, Sheet.MaxRow), EndCol);
            case "WRAPTEXT":
                return Sheet.GetCell(StartRow, StartCol).WrapText;
            case "HORIZONTALALIGNMENT":
                return Sheet.GetCell(StartRow, StartCol).Alignment switch
                {
                    TextAlignmentKind.Center => -4108,
                    TextAlignmentKind.Right => -4152,
                    _ => -4131
                };
            default:
                throw new VbaRuntimeException($"Unknown Range member: {name}");
        }
    }

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "VALUE":
            case "VALUE2":
                SetValue(value);
                break;
            case "FORMULA":
            {
                string f = VbaValueHelper.ToStr(value);
                for (int r = StartRow; r <= EndRow; r++)
                {
                    for (int c = StartCol; c <= EndCol; c++)
                    {
                        var cell = Sheet.GetCell(r, c);
                        cell.Formula = f.StartsWith('=') ? f : string.Empty;
                        cell.Value = f.StartsWith('=') ? FormulaEvaluator.Evaluate(f, Sheet, _runtime.Workbook, r, c) : f;
                    }
                }
                break;
            }
            case "NUMBERFORMAT":
            {
                string fmt = VbaValueHelper.ToStr(value);
                ForEachCell(c => c.NumberFormat = fmt);
                break;
            }
            case "WRAPTEXT":
            {
                bool w = VbaValueHelper.ToBool(value);
                ForEachCell(c => c.WrapText = w);
                break;
            }
            case "HORIZONTALALIGNMENT":
            {
                int al = VbaValueHelper.ToInt(value);
                var kind = al == -4108 ? TextAlignmentKind.Center : (al == -4152 ? TextAlignmentKind.Right : TextAlignmentKind.Left);
                ForEachCell(c => c.Alignment = kind);
                break;
            }
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "OFFSET":
            {
                int dr = args.Count > 0 && args[0] is not VbaMissingValue ? VbaValueHelper.ToInt(args[0]) : 0;
                int dc = args.Count > 1 && args[1] is not VbaMissingValue ? VbaValueHelper.ToInt(args[1]) : 0;
                return new VbaRange(_runtime, Sheet, StartRow + dr, StartCol + dc, EndRow + dr, EndCol + dc);
            }
            case "RESIZE":
            {
                int newRows = args.Count > 0 && args[0] is not VbaMissingValue ? Math.Max(1, VbaValueHelper.ToInt(args[0])) : RowCount;
                int newCols = args.Count > 1 && args[1] is not VbaMissingValue ? Math.Max(1, VbaValueHelper.ToInt(args[1])) : ColCount;
                return new VbaRange(_runtime, Sheet, StartRow, StartCol, StartRow + newRows - 1, StartCol + newCols - 1);
            }
            case "CELLS":
            {
                if (args.Count >= 2)
                {
                    int r = StartRow + VbaValueHelper.ToInt(args[0]) - 1;
                    int c = StartCol + VbaValueHelper.ToInt(args[1]) - 1;
                    return new VbaRange(_runtime, Sheet, r, c, r, c);
                }

                return this;
            }
            case "END":
            {
                int dir = args.Count > 0 ? VbaValueHelper.ToInt(args[0]) : -4121;
                return NavigateEnd(dir);
            }
            case "CLEAR":
                ForEachCell(c =>
                {
                    c.Value = string.Empty;
                    c.Formula = string.Empty;
                    c.BackgroundColorHex = string.Empty;
                    c.TextColorHex = string.Empty;
                    c.IsBold = false;
                    c.Borders = new CellBordersModel();
                });
                return null;
            case "CLEARCONTENTS":
                ForEachCell(c => { c.Value = string.Empty; c.Formula = string.Empty; });
                return null;
            case "CLEARFORMATS":
                ForEachCell(c =>
                {
                    c.BackgroundColorHex = string.Empty;
                    c.TextColorHex = string.Empty;
                    c.IsBold = false;
                    c.IsItalic = false;
                    c.Borders = new CellBordersModel();
                });
                return null;
            case "MERGE":
                if (RowCount > 1 || ColCount > 1)
                {
                    string rangeRef = $"{FormulaEvaluator.ToCellReference(StartRow, StartCol)}:{FormulaEvaluator.ToCellReference(EndRow, EndCol)}";
                    if (!Sheet.MergedRanges.Contains(rangeRef)) Sheet.MergedRanges.Add(rangeRef);
                    var origin = Sheet.GetCell(StartRow, StartCol);
                    origin.IsMergedOrigin = true;
                    origin.MergeAcross = ColCount - 1;
                    origin.MergeDown = RowCount - 1;
                }
                return null;
            case "UNMERGE":
                ForEachCell(c => { c.IsMergedOrigin = false; c.IsMergedChild = false; c.MergeAcross = 0; c.MergeDown = 0; });
                return null;
            case "COPY":
                if (args.Count > 0 && args[0] is VbaRange dest)
                {
                    CopyTo(dest);
                }
                return null;
            case "FIND":
                return FindCell(args);
            case "SELECT":
            case "ACTIVATE":
                _runtime.ActiveRange = this;
                return null;
            case "AUTOFIT":
                return null;
            case "ROWS":
            {
                var axis = new VbaRangeAxisCollection(this, true);
                return args.Count > 0 ? axis.InvokeMethod("Item", args) : axis;
            }
            case "COLUMNS":
            {
                var axis = new VbaRangeAxisCollection(this, false);
                return args.Count > 0 ? axis.InvokeMethod("Item", args) : axis;
            }
            default:
                throw new VbaRuntimeException($"Unknown Range method: {name}");
        }
    }

    private VbaRange NavigateEnd(int direction)
    {
        int r = StartRow;
        int c = StartCol;
        bool HasVal(int rr, int cc) => !string.IsNullOrEmpty(Sheet.TryGetCell(rr, cc)?.Value);
        int limitRow = Math.Max(Sheet.MaxRow + 10, 200);
        int limitCol = Math.Max(Sheet.MaxColumn + 10, 50);

        switch (direction)
        {
            case -4121: // xlDown
            {
                int next = r + 1;
                if (HasVal(r, c) && HasVal(next, c))
                {
                    while (next <= limitRow && HasVal(next, c)) next++;
                    return new VbaRange(_runtime, Sheet, next - 1, c, next - 1, c);
                }

                while (next <= limitRow && !HasVal(next, c)) next++;
                int target = next <= limitRow ? next : Math.Max(r, Sheet.MaxRow);
                return new VbaRange(_runtime, Sheet, target, c, target, c);
            }
            case -4162: // xlUp
            {
                int prev = r - 1;
                while (prev >= 1 && !HasVal(prev, c)) prev--;
                int target = Math.Max(1, prev);
                return new VbaRange(_runtime, Sheet, target, c, target, c);
            }
            case -4161: // xlToRight
            {
                int next = c + 1;
                if (HasVal(r, c) && HasVal(r, next))
                {
                    while (next <= limitCol && HasVal(r, next)) next++;
                    return new VbaRange(_runtime, Sheet, r, next - 1, r, next - 1);
                }

                while (next <= limitCol && !HasVal(r, next)) next++;
                int target = next <= limitCol ? next : Math.Max(c, Sheet.MaxColumn);
                return new VbaRange(_runtime, Sheet, r, target, r, target);
            }
            case -4159: // xlToLeft
            {
                int prev = c - 1;
                while (prev >= 1 && !HasVal(r, prev)) prev--;
                int target = Math.Max(1, prev);
                return new VbaRange(_runtime, Sheet, r, target, r, target);
            }
        }

        return this;
    }

    private void CopyTo(VbaRange dest)
    {
        for (int dr = 0; dr < RowCount; dr++)
        {
            for (int dc = 0; dc < ColCount; dc++)
            {
                var srcCell = Sheet.TryGetCell(StartRow + dr, StartCol + dc);
                if (srcCell == null) continue;
                var dstCell = dest.Sheet.GetCell(dest.StartRow + dr, dest.StartCol + dc);
                dstCell.Value = srcCell.Value;
                dstCell.Formula = srcCell.Formula;
                dstCell.NumberFormat = srcCell.NumberFormat;
                dstCell.BackgroundColorHex = srcCell.BackgroundColorHex;
                dstCell.TextColorHex = srcCell.TextColorHex;
                dstCell.IsBold = srcCell.IsBold;
                dstCell.IsItalic = srcCell.IsItalic;
                dstCell.Borders = srcCell.Borders.Clone();
            }
        }
    }

    private VbaRange? FindCell(List<object?> args)
    {
        string what = args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : string.Empty;
        for (int r = StartRow; r <= EndRow; r++)
        {
            for (int c = StartCol; c <= EndCol; c++)
            {
                var cell = Sheet.TryGetCell(r, c);
                if (cell != null && cell.Value.Contains(what, StringComparison.OrdinalIgnoreCase))
                {
                    return new VbaRange(_runtime, Sheet, r, c, r, c);
                }
            }
        }

        return null;
    }

    public void ForEachCell(Action<SpreadsheetCellModel> action)
    {
        for (int r = StartRow; r <= EndRow; r++)
        {
            for (int c = StartCol; c <= EndCol; c++)
            {
                action(Sheet.GetCell(r, c));
            }
        }
    }

    private static string FormatAbsAddr(int row, int col)
    {
        string a1 = FormulaEvaluator.ToCellReference(row, col);
        int i = 0;
        while (i < a1.Length && char.IsLetter(a1[i])) i++;
        return $"${a1.Substring(0, i)}${a1.Substring(i)}";
    }

    public object? GetDefaultValue() => GetValue();
    public void SetDefaultValue(object? value) => SetValue(value);

    public IEnumerator<VbaRange> GetEnumerator()
    {
        for (int r = StartRow; r <= EndRow; r++)
        {
            for (int c = StartCol; c <= EndCol; c++)
            {
                yield return new VbaRange(_runtime, Sheet, r, c, r, c);
            }
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaRangeAxisCollection : IVbaObject, IEnumerable<VbaRange>
{
    private readonly VbaRange _parent;
    private readonly bool _isRows;

    public VbaRangeAxisCollection(VbaRange parent, bool isRows)
    {
        _parent = parent;
        _isRows = isRows;
    }

    public object? GetMember(string name) => name.Equals("Count", StringComparison.OrdinalIgnoreCase)
        ? (_isRows ? _parent.RowCount : _parent.ColCount)
        : null;

    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Item", StringComparison.OrdinalIgnoreCase) && args.Count > 0)
        {
            int idx = Math.Max(1, VbaValueHelper.ToInt(args[0]));
            if (_isRows)
            {
                int r = _parent.StartRow + idx - 1;
                return new VbaRange(_runtimeFromParent(), _parent.Sheet, r, _parent.StartCol, r, _parent.EndCol);
            }

            int c = _parent.StartCol + idx - 1;
            return new VbaRange(_runtimeFromParent(), _parent.Sheet, _parent.StartRow, c, _parent.EndRow, c);
        }

        return null;
    }

    private VbaRuntime _runtimeFromParent() => new();
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }

    public IEnumerator<VbaRange> GetEnumerator()
    {
        if (_isRows)
        {
            for (int r = _parent.StartRow; r <= _parent.EndRow; r++)
            {
                yield return new VbaRange(_runtimeFromParent(), _parent.Sheet, r, _parent.StartCol, r, _parent.EndCol);
            }
        }
        else
        {
            for (int c = _parent.StartCol; c <= _parent.EndCol; c++)
            {
                yield return new VbaRange(_runtimeFromParent(), _parent.Sheet, _parent.StartRow, c, _parent.EndRow, c);
            }
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaRangeFont : IVbaObject
{
    private readonly VbaRange _range;
    public VbaRangeFont(VbaRange range) => _range = range;

    public object? GetMember(string name)
    {
        var cell = _range.Sheet.GetCell(_range.StartRow, _range.StartCol);
        return name.ToUpperInvariant() switch
        {
            "BOLD" => cell.IsBold,
            "ITALIC" => cell.IsItalic,
            "UNDERLINE" => cell.IsUnderline,
            "STRIKETHROUGH" => cell.IsStrikeThrough,
            "SIZE" => cell.FontSizePt,
            "NAME" => cell.FontFamily,
            "COLOR" => VbaValueHelper.HexToColorRef(string.IsNullOrEmpty(cell.TextColorHex) ? "000000" : cell.TextColorHex),
            _ => null
        };
    }

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "BOLD": _range.ForEachCell(c => c.IsBold = VbaValueHelper.ToBool(value)); break;
            case "ITALIC": _range.ForEachCell(c => c.IsItalic = VbaValueHelper.ToBool(value)); break;
            case "UNDERLINE": _range.ForEachCell(c => c.IsUnderline = VbaValueHelper.ToBool(value)); break;
            case "STRIKETHROUGH": _range.ForEachCell(c => c.IsStrikeThrough = VbaValueHelper.ToBool(value)); break;
            case "SIZE": _range.ForEachCell(c => c.FontSizePt = Math.Max(6, VbaValueHelper.ToDouble(value))); break;
            case "NAME": _range.ForEachCell(c => c.FontFamily = VbaValueHelper.ToStr(value)); break;
            case "COLOR":
            {
                string hex = VbaValueHelper.ColorRefToHex(VbaValueHelper.ToInt(value));
                _range.ForEachCell(c => c.TextColorHex = hex);
                break;
            }
            case "COLORINDEX":
            {
                string hex = VbaValueHelper.ColorIndexToHex(VbaValueHelper.ToInt(value));
                _range.ForEachCell(c => c.TextColorHex = hex);
                break;
            }
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaRangeInterior : IVbaObject
{
    private readonly VbaRange _range;
    public VbaRangeInterior(VbaRange range) => _range = range;

    public object? GetMember(string name)
    {
        var cell = _range.Sheet.GetCell(_range.StartRow, _range.StartCol);
        return name.ToUpperInvariant() switch
        {
            "COLOR" => VbaValueHelper.HexToColorRef(cell.BackgroundColorHex),
            _ => null
        };
    }

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "COLOR":
            {
                string hex = VbaValueHelper.ColorRefToHex(VbaValueHelper.ToInt(value));
                _range.ForEachCell(c => c.BackgroundColorHex = hex);
                break;
            }
            case "COLORINDEX":
            {
                int idx = VbaValueHelper.ToInt(value);
                string hex = idx < 0 ? string.Empty : VbaValueHelper.ColorIndexToHex(idx);
                _range.ForEachCell(c => c.BackgroundColorHex = hex);
                break;
            }
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaRangeBorders : IVbaObject
{
    private readonly VbaRange _range;
    public VbaRangeBorders(VbaRange range) => _range = range;

    public object? GetMember(string name) => name.Equals("LineStyle", StringComparison.OrdinalIgnoreCase)
        ? (_range.Sheet.GetCell(_range.StartRow, _range.StartCol).Borders.HasAny ? 1 : -4142)
        : null;

    public void SetMember(string name, object? value)
    {
        if (name.Equals("LineStyle", StringComparison.OrdinalIgnoreCase))
        {
            int style = VbaValueHelper.ToInt(value);
            var bStyle = style == -4142 ? CellBorderStyleKind.None : CellBorderStyleKind.Thin;
            _range.ForEachCell(c =>
            {
                c.Borders.Left.Style = bStyle;
                c.Borders.Right.Style = bStyle;
                c.Borders.Top.Style = bStyle;
                c.Borders.Bottom.Style = bStyle;
            });
        }
        else if (name.Equals("Color", StringComparison.OrdinalIgnoreCase))
        {
            string hex = VbaValueHelper.ColorRefToHex(VbaValueHelper.ToInt(value));
            _range.ForEachCell(c =>
            {
                c.Borders.Left.ColorHex = hex;
                c.Borders.Right.ColorHex = hex;
                c.Borders.Top.ColorHex = hex;
                c.Borders.Bottom.ColorHex = hex;
            });
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

// =========================================================================
// Word Object Model
// =========================================================================

public sealed class VbaWordDocument : IVbaObject
{
    public WordDocumentModel Document { get; }
    public VbaWordDocument(WordDocumentModel doc) => Document = doc;

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "NAME" or "TITLE" => Document.Title,
        "PARAGRAPHS" => new VbaWordParagraphs(Document),
        "TABLES" => new VbaWordTables(Document),
        "CONTENT" => new VbaWordDocRange(Document),
        _ => throw new VbaRuntimeException($"Unknown Document member: {name}")
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Title", StringComparison.OrdinalIgnoreCase)) Document.Title = VbaValueHelper.ToStr(value);
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Range", StringComparison.OrdinalIgnoreCase)) return new VbaWordDocRange(Document);
        return null;
    }

    public object? GetDefaultValue() => Document.Title;
    public void SetDefaultValue(object? value) => Document.Title = VbaValueHelper.ToStr(value);
}

public sealed class VbaWordParagraphs : IVbaObject, IEnumerable<VbaWordParagraph>
{
    private readonly WordDocumentModel _doc;
    public VbaWordParagraphs(WordDocumentModel doc) => _doc = doc;

    public object? GetMember(string name) => name.Equals("Count", StringComparison.OrdinalIgnoreCase) ? _doc.Paragraphs.Count : null;
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Item", StringComparison.OrdinalIgnoreCase) && args.Count > 0)
        {
            int idx = VbaValueHelper.ToInt(args[0]) - 1;
            if (idx >= 0 && idx < _doc.Paragraphs.Count) return new VbaWordParagraph(_doc.Paragraphs[idx]);
        }

        if (name.Equals("Add", StringComparison.OrdinalIgnoreCase))
        {
            var p = new WordParagraphModel();
            string text = args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : string.Empty;
            if (!string.IsNullOrEmpty(text)) p.Runs.Add(new WordRunModel { Text = text });
            _doc.Paragraphs.Add(p);
            _doc.Blocks.Add(p);
            return new VbaWordParagraph(p);
        }

        return null;
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<VbaWordParagraph> GetEnumerator() => _doc.Paragraphs.Select(p => new VbaWordParagraph(p)).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaWordParagraph : IVbaObject
{
    private readonly WordParagraphModel _para;
    public VbaWordParagraph(WordParagraphModel para) => _para = para;

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "RANGE" => new VbaWordParaRange(_para),
        "TEXT" => _para.FullText,
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Text", StringComparison.OrdinalIgnoreCase))
        {
            _para.Runs.Clear();
            _para.Runs.Add(new WordRunModel { Text = VbaValueHelper.ToStr(value) });
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => _para.FullText;
    public void SetDefaultValue(object? value) => SetMember("Text", value);
}

public sealed class VbaWordParaRange : IVbaObject
{
    private readonly WordParagraphModel _para;
    public VbaWordParaRange(WordParagraphModel para) => _para = para;

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "TEXT" => _para.FullText,
        "FONT" => new VbaWordParaFont(_para),
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Text", StringComparison.OrdinalIgnoreCase))
        {
            _para.Runs.Clear();
            _para.Runs.Add(new WordRunModel { Text = VbaValueHelper.ToStr(value) });
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        string t = args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : string.Empty;
        if (name.Equals("InsertAfter", StringComparison.OrdinalIgnoreCase))
        {
            _para.Runs.Add(new WordRunModel { Text = t });
        }
        else if (name.Equals("InsertBefore", StringComparison.OrdinalIgnoreCase))
        {
            _para.Runs.Insert(0, new WordRunModel { Text = t });
        }

        return null;
    }

    public object? GetDefaultValue() => _para.FullText;
    public void SetDefaultValue(object? value) => SetMember("Text", value);
}

public sealed class VbaWordParaFont : IVbaObject
{
    private readonly WordParagraphModel _para;
    public VbaWordParaFont(WordParagraphModel para) => _para = para;

    public object? GetMember(string name)
    {
        var r = _para.Runs.FirstOrDefault();
        return name.ToUpperInvariant() switch
        {
            "BOLD" => r?.IsBold ?? false,
            "ITALIC" => r?.IsItalic ?? false,
            "SIZE" => r?.FontSizePt ?? 11.0,
            "NAME" => r?.FontFamily ?? "Yu Gothic UI",
            _ => null
        };
    }

    public void SetMember(string name, object? value)
    {
        foreach (var r in _para.Runs)
        {
            switch (name.ToUpperInvariant())
            {
                case "BOLD": r.IsBold = VbaValueHelper.ToBool(value); break;
                case "ITALIC": r.IsItalic = VbaValueHelper.ToBool(value); break;
                case "SIZE": r.FontSizePt = VbaValueHelper.ToDouble(value); break;
                case "NAME": r.FontFamily = VbaValueHelper.ToStr(value); break;
                case "COLOR": r.TextColorHex = VbaValueHelper.ColorRefToHex(VbaValueHelper.ToInt(value)); break;
            }
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWordDocRange : IVbaObject
{
    private readonly WordDocumentModel _doc;
    public VbaWordDocRange(WordDocumentModel doc) => _doc = doc;

    public object? GetMember(string name) => name.Equals("Text", StringComparison.OrdinalIgnoreCase)
        ? string.Join(Environment.NewLine, _doc.Paragraphs.Select(p => p.FullText))
        : null;

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Text", StringComparison.OrdinalIgnoreCase))
        {
            _doc.Paragraphs.Clear();
            _doc.Blocks.Clear();
            foreach (string line in VbaValueHelper.ToStr(value).Replace("\r\n", "\n").Split('\n'))
            {
                var p = new WordParagraphModel();
                p.Runs.Add(new WordRunModel { Text = line });
                _doc.Paragraphs.Add(p);
                _doc.Blocks.Add(p);
            }
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        string text = args.Count > 0 ? VbaValueHelper.ToStr(args[0]) : string.Empty;
        if (name.Equals("InsertAfter", StringComparison.OrdinalIgnoreCase))
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { Text = text });
            _doc.Paragraphs.Add(p);
            _doc.Blocks.Add(p);
        }
        else if (name.Equals("InsertBefore", StringComparison.OrdinalIgnoreCase))
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { Text = text });
            _doc.Paragraphs.Insert(0, p);
            _doc.Blocks.Insert(0, p);
        }

        return null;
    }

    public object? GetDefaultValue() => GetMember("Text");
    public void SetDefaultValue(object? value) => SetMember("Text", value);
}

public sealed class VbaWordTables : IVbaObject
{
    private readonly WordDocumentModel _doc;
    public VbaWordTables(WordDocumentModel doc) => _doc = doc;

    public object? GetMember(string name) => name.Equals("Count", StringComparison.OrdinalIgnoreCase) ? _doc.Tables.Count : null;
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Item", StringComparison.OrdinalIgnoreCase) && args.Count > 0)
        {
            int idx = VbaValueHelper.ToInt(args[0]) - 1;
            if (idx >= 0 && idx < _doc.Tables.Count) return new VbaWordTable(_doc.Tables[idx]);
        }
        else if (name.Equals("Add", StringComparison.OrdinalIgnoreCase))
        {
            int rows = args.Count > 0 ? Math.Max(1, VbaValueHelper.ToInt(args[0])) : 2;
            int cols = args.Count > 1 ? Math.Max(1, VbaValueHelper.ToInt(args[1])) : 2;
            var tbl = new WordTableModel { RowCount = rows, ColumnCount = cols };
            for (int r = 0; r < rows; r++)
            {
                var row = new List<WordTableCellModel>();
                for (int c = 0; c < cols; c++) row.Add(new WordTableCellModel());
                tbl.Rows.Add(row);
            }
            _doc.Tables.Add(tbl);
            _doc.Blocks.Add(tbl);
            return new VbaWordTable(tbl);
        }

        return null;
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWordTable : IVbaObject
{
    private readonly WordTableModel _table;
    public VbaWordTable(WordTableModel table) => _table = table;

    public object? GetMember(string name) => null;
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Cell", StringComparison.OrdinalIgnoreCase) && args.Count >= 2)
        {
            int r = VbaValueHelper.ToInt(args[0]) - 1;
            int c = VbaValueHelper.ToInt(args[1]) - 1;
            if (r >= 0 && r < _table.Rows.Count && c >= 0 && c < _table.Rows[r].Count)
            {
                return new VbaWordTableCell(_table.Rows[r][c]);
            }
        }

        return null;
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaWordTableCell : IVbaObject
{
    private readonly WordTableCellModel _cell;
    public VbaWordTableCell(WordTableCellModel cell) => _cell = cell;
    public object? GetMember(string name) => name.Equals("Range", StringComparison.OrdinalIgnoreCase) || name.Equals("Text", StringComparison.OrdinalIgnoreCase) ? this : null;
    public void SetMember(string name, object? value) { _cell.Text = VbaValueHelper.ToStr(value); }
    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => _cell.Text;
    public void SetDefaultValue(object? value) => _cell.Text = VbaValueHelper.ToStr(value);
}

// =========================================================================
// PowerPoint Object Model
// =========================================================================

public sealed class VbaPresentation : IVbaObject
{
    public PresentationModel Presentation { get; }
    public VbaPresentation(PresentationModel pres) => Presentation = pres;

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "NAME" or "TITLE" => Presentation.Title,
        "SLIDES" => new VbaSlides(Presentation),
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        if (name.Equals("Title", StringComparison.OrdinalIgnoreCase)) Presentation.Title = VbaValueHelper.ToStr(value);
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => Presentation.Title;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaSlides : IVbaObject, IEnumerable<VbaSlide>
{
    private readonly PresentationModel _pres;
    public VbaSlides(PresentationModel pres) => _pres = pres;

    public object? GetMember(string name) => name.Equals("Count", StringComparison.OrdinalIgnoreCase) ? _pres.Slides.Count : null;
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Item", StringComparison.OrdinalIgnoreCase) && args.Count > 0)
        {
            int idx = VbaValueHelper.ToInt(args[0]) - 1;
            if (idx >= 0 && idx < _pres.Slides.Count) return new VbaSlide(_pres.Slides[idx], idx + 1);
        }
        else if (name.Equals("Add", StringComparison.OrdinalIgnoreCase))
        {
            var slide = new SlideModel { Title = $"スライド {_pres.Slides.Count + 1}" };
            _pres.Slides.Add(slide);
            return new VbaSlide(slide, _pres.Slides.Count);
        }

        return null;
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<VbaSlide> GetEnumerator() => _pres.Slides.Select((s, i) => new VbaSlide(s, i + 1)).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaSlide : IVbaObject
{
    private readonly SlideModel _slide;
    private readonly int _index;
    public VbaSlide(SlideModel slide, int index) { _slide = slide; _index = index; }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "SLIDEINDEX" => _index,
        "NAME" or "TITLE" => _slide.Title,
        "NOTES" => _slide.Notes,
        "BACKGROUNDCOLOR" => _slide.BackgroundColorHex,
        "SHAPES" => new VbaSlideShapes(_slide),
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "NAME":
            case "TITLE":
                _slide.Title = VbaValueHelper.ToStr(value);
                break;
            case "NOTES":
                _slide.Notes = VbaValueHelper.ToStr(value);
                break;
            case "BACKGROUNDCOLOR":
                _slide.BackgroundColorHex = VbaValueHelper.ToStr(value).TrimStart('#');
                break;
        }
    }

    public object? InvokeMethod(string name, List<object?> args) => null;
    public object? GetDefaultValue() => _slide.Title;
    public void SetDefaultValue(object? value) { }
}

public sealed class VbaSlideShapes : IVbaObject, IEnumerable<VbaSlideShape>
{
    private readonly SlideModel _slide;
    public VbaSlideShapes(SlideModel slide) => _slide = slide;

    public object? GetMember(string name) => name.Equals("Count", StringComparison.OrdinalIgnoreCase) ? _slide.Shapes.Count : null;
    public void SetMember(string name, object? value) { }

    public object? InvokeMethod(string name, List<object?> args)
    {
        switch (name.ToUpperInvariant())
        {
            case "ITEM":
                if (args.Count > 0)
                {
                    int idx = VbaValueHelper.ToInt(args[0]) - 1;
                    if (idx >= 0 && idx < _slide.Shapes.Count) return new VbaSlideShape(_slide, _slide.Shapes[idx]);
                }
                return null;
            case "ADDSHAPE":
            {
                var sh = new SlideShapeModel
                {
                    ShapeKind = ShapeKind.Rectangle,
                    Left = args.Count > 1 ? VbaValueHelper.ToDouble(args[1]) : 100,
                    Top = args.Count > 2 ? VbaValueHelper.ToDouble(args[2]) : 100,
                    Width = args.Count > 3 ? VbaValueHelper.ToDouble(args[3]) : 200,
                    Height = args.Count > 4 ? VbaValueHelper.ToDouble(args[4]) : 100
                };
                _slide.Shapes.Add(sh);
                return new VbaSlideShape(_slide, sh);
            }
            case "ADDTEXTBOX":
            {
                var sh = new SlideShapeModel
                {
                    ShapeKind = ShapeKind.TextBox,
                    FillColorHex = "Transparent",
                    TextColorHex = "000000",
                    Left = args.Count > 1 ? VbaValueHelper.ToDouble(args[1]) : 100,
                    Top = args.Count > 2 ? VbaValueHelper.ToDouble(args[2]) : 100,
                    Width = args.Count > 3 ? VbaValueHelper.ToDouble(args[3]) : 300,
                    Height = args.Count > 4 ? VbaValueHelper.ToDouble(args[4]) : 60
                };
                _slide.Shapes.Add(sh);
                return new VbaSlideShape(_slide, sh);
            }
            default:
                return null;
        }
    }

    public object? GetDefaultValue() => this;
    public void SetDefaultValue(object? value) { }
    public IEnumerator<VbaSlideShape> GetEnumerator() => _slide.Shapes.Select(s => new VbaSlideShape(_slide, s)).GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class VbaSlideShape : IVbaObject
{
    private readonly SlideModel _slide;
    private readonly SlideShapeModel _shape;
    public VbaSlideShape(SlideModel slide, SlideShapeModel shape) { _slide = slide; _shape = shape; }

    public object? GetMember(string name) => name.ToUpperInvariant() switch
    {
        "TEXT" or "TEXTFRAME" => _shape.Text,
        "LEFT" => _shape.Left,
        "TOP" => _shape.Top,
        "WIDTH" => _shape.Width,
        "HEIGHT" => _shape.Height,
        "ROTATION" => _shape.RotationDeg,
        "FILLCOLOR" => _shape.FillColorHex,
        _ => null
    };

    public void SetMember(string name, object? value)
    {
        switch (name.ToUpperInvariant())
        {
            case "TEXT": _shape.Text = VbaValueHelper.ToStr(value); break;
            case "LEFT": _shape.Left = VbaValueHelper.ToDouble(value); break;
            case "TOP": _shape.Top = VbaValueHelper.ToDouble(value); break;
            case "WIDTH": _shape.Width = VbaValueHelper.ToDouble(value); break;
            case "HEIGHT": _shape.Height = VbaValueHelper.ToDouble(value); break;
            case "ROTATION": _shape.RotationDeg = VbaValueHelper.ToDouble(value); break;
            case "FILLCOLOR": _shape.FillColorHex = VbaValueHelper.ToStr(value).TrimStart('#'); break;
        }
    }

    public object? InvokeMethod(string name, List<object?> args)
    {
        if (name.Equals("Delete", StringComparison.OrdinalIgnoreCase)) _slide.Shapes.Remove(_shape);
        return null;
    }

    public object? GetDefaultValue() => _shape.Text;
    public void SetDefaultValue(object? value) => _shape.Text = VbaValueHelper.ToStr(value);
}
