namespace KanoAyuOffice.Core.Excel.Formula;

public enum FunctionCategoryKind
{
    LookupAndArray,
    LogicalAndLambda,
    MathAndTrig,
    Statistical,
    Text,
    DateAndTime,
    Financial,
    Database,
    Engineering,
    Information
}

public sealed record FunctionMetadata(
    string Name,
    FunctionCategoryKind Category,
    string Syntax,
    string Description);

public static class FunctionCatalog
{
    private static readonly List<FunctionMetadata> Items = BuildCatalog();

    public static IReadOnlyList<FunctionMetadata> All => Items;

    public static IEnumerable<FunctionMetadata> Search(string? keyword, FunctionCategoryKind? category = null)
    {
        IEnumerable<FunctionMetadata> query = Items;
        if (category.HasValue)
        {
            query = query.Where(x => x.Category == category.Value);
        }

        if (!string.IsNullOrWhiteSpace(keyword))
        {
            string kw = keyword.Trim();
            query = query.Where(x =>
                x.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                x.Description.Contains(kw, StringComparison.OrdinalIgnoreCase));
        }

        return query.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase);
    }

    private static List<FunctionMetadata> BuildCatalog()
    {
        var list = new List<FunctionMetadata>();
        void Add(string name, FunctionCategoryKind cat, string syn, string desc)
            => list.Add(new FunctionMetadata(name, cat, syn, desc));

        // Lookup & Dynamic Array
        Add("XLOOKUP", FunctionCategoryKind.LookupAndArray, "XLOOKUP(検索値, 検索範囲, 戻り範囲, [見つからない場合], [一致モード], [検索モード])", "範囲または配列を検索し、最初に一致した項目に対応する値を返します。");
        Add("XMATCH", FunctionCategoryKind.LookupAndArray, "XMATCH(検索値, 検索配列, [一致モード], [検索モード])", "配列またはセル範囲内の項目の相対位置を返します。");
        Add("VLOOKUP", FunctionCategoryKind.LookupAndArray, "VLOOKUP(検索値, 範囲, 列番号, [検索の型])", "テーブルの先頭列で値を検索し、指定した列の値を返します。");
        Add("HLOOKUP", FunctionCategoryKind.LookupAndArray, "HLOOKUP(検索値, 範囲, 行番号, [検索の型])", "テーブルの先頭行で値を検索し、指定した行の値を返します。");
        Add("INDEX", FunctionCategoryKind.LookupAndArray, "INDEX(配列, 行番号, [列番号])", "行番号と列番号で指定された要素の値を返します。");
        Add("MATCH", FunctionCategoryKind.LookupAndArray, "MATCH(検査値, 検査範囲, [照合の型])", "範囲内で指定項目に一致する相対位置を返します。");
        Add("FILTER", FunctionCategoryKind.LookupAndArray, "FILTER(配列, 含む, [空の場合])", "指定した条件に基づいてデータ範囲を抽出します。");
        Add("SORT", FunctionCategoryKind.LookupAndArray, "SORT(配列, [並べ替えインデックス], [並べ替え順序], [基準])", "範囲または配列の内容を並べ替えます。");
        Add("SORTBY", FunctionCategoryKind.LookupAndArray, "SORTBY(配列, 基準配列1, [並べ替え順序1], ...)", "別の配列の値に基づいて配列を並べ替えます。");
        Add("UNIQUE", FunctionCategoryKind.LookupAndArray, "UNIQUE(配列, [列の比較], [回数指定])", "一意の値の一覧を返します。");
        Add("SEQUENCE", FunctionCategoryKind.LookupAndArray, "SEQUENCE(行, [列], [開始], [目盛り])", "連続した数値の配列を生成します。");
        Add("RANDARRAY", FunctionCategoryKind.LookupAndArray, "RANDARRAY([行], [列], [最小], [最大], [整数])", "乱数の配列を返します。");
        Add("VSTACK", FunctionCategoryKind.LookupAndArray, "VSTACK(配列1, [配列2], ...)", "複数の配列を縦方向に連結します。");
        Add("HSTACK", FunctionCategoryKind.LookupAndArray, "HSTACK(配列1, [配列2], ...)", "複数の配列を横方向に連結します。");
        Add("TAKE", FunctionCategoryKind.LookupAndArray, "TAKE(配列, 行数, [列数])", "配列の先頭または末尾から指定数の行または列を抽出します。");
        Add("DROP", FunctionCategoryKind.LookupAndArray, "DROP(配列, 行数, [列数])", "配列の先頭または末尾から指定数の行または列を除外します。");
        Add("GROUPBY", FunctionCategoryKind.LookupAndArray, "GROUPBY(行フィールド, 値, 集計関数)", "指定されたフィールドでデータをグループ化して集計します。");
        Add("PIVOTBY", FunctionCategoryKind.LookupAndArray, "PIVOTBY(行フィールド, 列フィールド, 値, 集計関数)", "行と列の2軸でデータを集計します。");
        Add("TEXTSPLIT", FunctionCategoryKind.LookupAndArray, "TEXTSPLIT(テキスト, 列区切り文字, [行区切り文字])", "区切り文字を使用してテキストを行列に分割します。");
        Add("TEXTBEFORE", FunctionCategoryKind.LookupAndArray, "TEXTBEFORE(テキスト, 区切り文字, [インスタンス番号])", "区切り文字より前のテキストを返します。");
        Add("TEXTAFTER", FunctionCategoryKind.LookupAndArray, "TEXTAFTER(テキスト, 区切り文字, [インスタンス番号])", "区切り文字より後のテキストを返します。");
        Add("REGEXEXTRACT", FunctionCategoryKind.LookupAndArray, "REGEXEXTRACT(テキスト, パターン, [モード])", "正規表現に一致する部分文字列を抽出します。");
        Add("REGEXREPLACE", FunctionCategoryKind.LookupAndArray, "REGEXREPLACE(テキスト, パターン, 置換文字列)", "正規表現に一致する部分を置換します。");
        Add("REGEXTEST", FunctionCategoryKind.LookupAndArray, "REGEXTEST(テキスト, パターン)", "テキストが正規表現に一致するか判定します。");

        // Logical & Lambda
        Add("IF", FunctionCategoryKind.LogicalAndLambda, "IF(論理式, 真の場合, [偽の場合])", "条件に応じて異なる値を返します。");
        Add("IFS", FunctionCategoryKind.LogicalAndLambda, "IFS(条件1, 値1, [条件2, 値2], ...)", "複数の条件を順番に判定し最初にTRUEになった値を返します。");
        Add("SWITCH", FunctionCategoryKind.LogicalAndLambda, "SWITCH(式, 値1, 結果1, ..., [既定値])", "式を複数の値と比較し一致した結果を返します。");
        Add("IFERROR", FunctionCategoryKind.LogicalAndLambda, "IFERROR(値, エラーの場合の値)", "数式がエラーになる場合に代替値を返します。");
        Add("LET", FunctionCategoryKind.LogicalAndLambda, "LET(名前1, 値1, ..., 計算)", "計算結果に名前を割り当てて式内で再利用します。");
        Add("LAMBDA", FunctionCategoryKind.LogicalAndLambda, "LAMBDA([引数1], ..., 計算)", "再利用可能なカスタム関数を定義します。");
        Add("MAP", FunctionCategoryKind.LogicalAndLambda, "MAP(配列1, ..., LAMBDA)", "配列の各要素にLAMBDAを適用して新しい配列を返します。");
        Add("REDUCE", FunctionCategoryKind.LogicalAndLambda, "REDUCE(初期値, 配列, LAMBDA)", "LAMBDAで配列を集計して1つの値にまとめます。");
        Add("BYROW", FunctionCategoryKind.LogicalAndLambda, "BYROW(配列, LAMBDA)", "配列の各行にLAMBDAを適用します。");
        Add("BYCOL", FunctionCategoryKind.LogicalAndLambda, "BYCOL(配列, LAMBDA)", "配列の各列にLAMBDAを適用します。");
        Add("AND", FunctionCategoryKind.LogicalAndLambda, "AND(論理式1, [論理式2], ...)", "すべての引数がTRUEのときTRUEを返します。");
        Add("OR", FunctionCategoryKind.LogicalAndLambda, "OR(論理式1, [論理式2], ...)", "いずれかの引数がTRUEのときTRUEを返します。");

        // Math
        Add("SUM", FunctionCategoryKind.MathAndTrig, "SUM(数値1, [数値2], ...)", "数値の合計を求めます。");
        Add("SUMIF", FunctionCategoryKind.MathAndTrig, "SUMIF(範囲, 条件, [合計範囲])", "指定した条件を満たすセルを合計します。");
        Add("SUMIFS", FunctionCategoryKind.MathAndTrig, "SUMIFS(合計対象範囲, 条件範囲1, 条件1, ...)", "複数の条件を満たすセルを合計します。");
        Add("SUMPRODUCT", FunctionCategoryKind.MathAndTrig, "SUMPRODUCT(配列1, [配列2], ...)", "対応する配列要素の積の合計を返します。");
        Add("ROUND", FunctionCategoryKind.MathAndTrig, "ROUND(数値, 桁数)", "数値を指定桁数で四捨五入します。");
        Add("ROUNDUP", FunctionCategoryKind.MathAndTrig, "ROUNDUP(数値, 桁数)", "数値を切り上げます。");
        Add("ROUNDDOWN", FunctionCategoryKind.MathAndTrig, "ROUNDDOWN(数値, 桁数)", "数値を切り捨てます。");
        Add("ABS", FunctionCategoryKind.MathAndTrig, "ABS(数値)", "絶対値を返します。");
        Add("MOD", FunctionCategoryKind.MathAndTrig, "MOD(数値, 除数)", "割り算の余りを返します。");
        Add("SUBTOTAL", FunctionCategoryKind.MathAndTrig, "SUBTOTAL(集計方法, 参照1, ...)", "指定された方法で集計値を計算します。");

        // Statistical
        Add("AVERAGE", FunctionCategoryKind.Statistical, "AVERAGE(数値1, [数値2], ...)", "平均値を計算します。");
        Add("AVERAGEIFS", FunctionCategoryKind.Statistical, "AVERAGEIFS(平均対象範囲, 条件範囲1, 条件1, ...)", "複数条件を満たすセルの平均値を計算します。");
        Add("COUNT", FunctionCategoryKind.Statistical, "COUNT(値1, [値2], ...)", "数値が含まれるセルの個数を数えます。");
        Add("COUNTA", FunctionCategoryKind.Statistical, "COUNTA(値1, [値2], ...)", "空白でないセルの個数を数えます。");
        Add("COUNTIF", FunctionCategoryKind.Statistical, "COUNTIF(範囲, 条件)", "条件に一致するセルの個数を数えます。");
        Add("COUNTIFS", FunctionCategoryKind.Statistical, "COUNTIFS(条件範囲1, 条件1, ...)", "複数の条件をすべて満たすセルの個数を数えます。");
        Add("MAX", FunctionCategoryKind.Statistical, "MAX(数値1, [数値2], ...)", "最大値を返します。");
        Add("MIN", FunctionCategoryKind.Statistical, "MIN(数値1, [数値2], ...)", "最小値を返します。");
        Add("MEDIAN", FunctionCategoryKind.Statistical, "MEDIAN(数値1, [数値2], ...)", "中央値を返します。");
        Add("STDEV.S", FunctionCategoryKind.Statistical, "STDEV.S(数値1, [数値2], ...)", "標本標準偏差を計算します。");
        Add("CORREL", FunctionCategoryKind.Statistical, "CORREL(配列1, 配列2)", "2つのデータ配列の相関係数を返します。");
        Add("NORM.DIST", FunctionCategoryKind.Statistical, "NORM.DIST(x, 平均, 標準偏差, 関数形式)", "正規分布の確率密度または累積分布を返します。");

        // Text
        Add("CONCAT", FunctionCategoryKind.Text, "CONCAT(文字列1, [文字列2], ...)", "複数の文字列を結合します。");
        Add("TEXTJOIN", FunctionCategoryKind.Text, "TEXTJOIN(区切り文字, 空のセルを無視, テキスト1, ...)", "区切り文字でテキストを連結します。");
        Add("LEFT", FunctionCategoryKind.Text, "LEFT(文字列, [文字数])", "左端から指定文字数を取り出します。");
        Add("RIGHT", FunctionCategoryKind.Text, "RIGHT(文字列, [文字数])", "右端から指定文字数を取り出します。");
        Add("MID", FunctionCategoryKind.Text, "MID(文字列, 開始位置, 文字数)", "指定位置から指定文字数を取り出します。");
        Add("LEN", FunctionCategoryKind.Text, "LEN(文字列)", "文字数を返します。");
        Add("SUBSTITUTE", FunctionCategoryKind.Text, "SUBSTITUTE(文字列, 検索文字列, 置換文字列, [置換対象])", "指定した文字を別の文字に置き換えます。");
        Add("TEXT", FunctionCategoryKind.Text, "TEXT(値, 表示形式)", "数値を指定書式の文字列に変換します。");

        // Date & Time
        Add("TODAY", FunctionCategoryKind.DateAndTime, "TODAY()", "現在の日付をシリアル値で返します。");
        Add("NOW", FunctionCategoryKind.DateAndTime, "NOW()", "現在の日付と時刻をシリアル値で返します。");
        Add("DATE", FunctionCategoryKind.DateAndTime, "DATE(年, 月, 日)", "指定した年月日のシリアル値を返します。");
        Add("DATEDIF", FunctionCategoryKind.DateAndTime, "DATEDIF(開始日, 終了日, 単位)", "2つの日付の期間（年・月・日）を計算します。");
        Add("EOMONTH", FunctionCategoryKind.DateAndTime, "EOMONTH(開始日, 月)", "指定した月数だけ前後の月末日を返します。");
        Add("NETWORKDAYS", FunctionCategoryKind.DateAndTime, "NETWORKDAYS(開始日, 終了日, [祭日])", "土日祝日を除いた稼働日数を返します。");
        Add("WORKDAY", FunctionCategoryKind.DateAndTime, "WORKDAY(開始日, 日数, [祭日])", "稼働日ベースで前後した日付を返します。");

        // Financial
        Add("PMT", FunctionCategoryKind.Financial, "PMT(利率, 期間, 現在価値, [将来価値], [支払期日])", "ローンの定期支払額を計算します。");
        Add("FV", FunctionCategoryKind.Financial, "FV(利率, 期間, 定期支払額, [現在価値], [支払期日])", "投資の将来価値を計算します。");
        Add("PV", FunctionCategoryKind.Financial, "PV(利率, 期間, 定期支払額, [将来価値], [支払期日])", "投資の現在価値を計算します。");
        Add("NPV", FunctionCategoryKind.Financial, "NPV(割引率, 値1, [値2], ...)", "正味現在価値を計算します。");
        Add("IRR", FunctionCategoryKind.Financial, "IRR(値, [推定値])", "内部利益率を計算します。");

        // Database & Eng & Info
        Add("DSUM", FunctionCategoryKind.Database, "DSUM(データベース, フィールド, 条件)", "データベースから条件に一致するレコードを合計します。");
        Add("DGET", FunctionCategoryKind.Database, "DGET(データベース, フィールド, 条件)", "データベースから条件に一致する単一の値を抽出します。");
        Add("CONVERT", FunctionCategoryKind.Engineering, "CONVERT(数値, 変換前単位, 変換後単位)", "数値の単位系を変換します。");
        Add("ISBLANK", FunctionCategoryKind.Information, "ISBLANK(テストの対象)", "セルが空白のときTRUEを返します。");
        Add("ISERROR", FunctionCategoryKind.Information, "ISERROR(テストの対象)", "値がエラーのときTRUEを返します。");

        // 登録済みの残り全関数も自動補足登録
        var existing = new HashSet<string>(list.Select(x => x.Name), StringComparer.OrdinalIgnoreCase);
        foreach (string regName in FunctionRegistry.GetRegisteredNames().OrderBy(n => n))
        {
            if (existing.Contains(regName)) continue;
            list.Add(new FunctionMetadata(regName, GuessCategory(regName), $"{regName}(...)", $"{regName} 関数"));
        }

        return list;
    }

    private static FunctionCategoryKind GuessCategory(string name)
    {
        string u = name.ToUpperInvariant();
        if (u.StartsWith("IS") || u is "N" or "NA" or "TYPE" or "ERROR.TYPE" or "SHEET" or "SHEETS" or "INFO" or "CELL")
            return FunctionCategoryKind.Information;
        if (u.StartsWith("D") && u.Length <= 8 && (u.Contains("SUM") || u.Contains("AVG") || u.Contains("AVERAGE") || u.Contains("COUNT") || u.Contains("MAX") || u.Contains("MIN") || u.Contains("VAR") || u.Contains("STDEV") || u.Contains("PRODUCT")))
            return FunctionCategoryKind.Database;
        if (u.Contains("2") || u.StartsWith("BIT") || u.StartsWith("IM") || u is "DELTA" or "GESTEP" or "ERF" or "ERFC" or "COMPLEX")
            return FunctionCategoryKind.Engineering;
        if (u is "PPMT" or "IPMT" or "NPER" or "RATE" or "XNPV" or "XIRR" or "MIRR" or "SLN" or "SYD" or "DB" or "DDB" or "EFFECT" or "NOMINAL" or "CUMIPMT" or "CUMPRINC" or "PDURATION" or "RRI")
            return FunctionCategoryKind.Financial;
        if (u is "YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND" or "TIME" or "DATEVALUE" or "TIMEVALUE" or "WEEKDAY" or "WEEKNUM" or "ISOWEEKNUM" or "EDATE" or "DAYS" or "DAYS360" or "YEARFRAC" or "NETWORKDAYS.INTL" or "WORKDAY.INTL" or "DATA")
            return FunctionCategoryKind.DateAndTime;
        if (u.Contains("SIN") || u.Contains("COS") || u.Contains("TAN") || u.Contains("LOG") || u.Contains("SUM") || u.StartsWith("M") && u.Length <= 8)
            return FunctionCategoryKind.MathAndTrig;
        return FunctionCategoryKind.Statistical;
    }
}
