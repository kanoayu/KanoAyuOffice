using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Word;

public enum ProofreadSeverityKind
{
    Error,
    Warning,
    Suggestion
}

public enum ProofreadRuleKind
{
    DuplicateWord,
    RedundantExpr,
    RaNuki,
    TypoAndKanji,
    StyleMix,
    Punctuation,
    BracketMismatch,
    SpacingAndWidth,
    LongSentence,
    EnglishTypo
}

public enum ProofreadFilterKind
{
    All,
    ErrorsAndWarnings,
    SuggestionsOnly
}

public sealed class ProofreadIssueModel
{
    public int BlockIndex { get; set; }

    public int ParagraphNumber { get; set; }

    public int StartIndex { get; set; }

    public int Length { get; set; }

    public string MatchedText { get; set; } = string.Empty;

    public string SuggestedText { get; set; } = string.Empty;

    public ProofreadRuleKind RuleKind { get; set; }

    public ProofreadSeverityKind Severity { get; set; }

    public string CategoryLabel { get; set; } = string.Empty;

    public string Message { get; set; } = string.Empty;

    public string ContextSnippet { get; set; } = string.Empty;

    public bool CanAutoFix => !string.IsNullOrEmpty(SuggestedText) || RuleKind == ProofreadRuleKind.DuplicateWord;
}

public sealed class ProofreadOptions
{
    public HashSet<ProofreadRuleKind> DisabledRules { get; set; } = new();

    public int LongSentenceLimit { get; set; } = 100;
}

public sealed class ProofreadReportModel
{
    public List<ProofreadIssueModel> Issues { get; set; } = new();

    public int TotalChars { get; set; }

    public int NonSpaceChars { get; set; }

    public int ParagraphCount { get; set; }

    public int SentenceCount { get; set; }

    public int DesuMasuCount { get; set; }

    public int DaDearuCount { get; set; }

    public double ReadMinutes { get; set; }

    public int ErrorCount => Issues.Count(i => i.Severity == ProofreadSeverityKind.Error);

    public int WarningCount => Issues.Count(i => i.Severity == ProofreadSeverityKind.Warning);

    public int SuggestionCount => Issues.Count(i => i.Severity == ProofreadSeverityKind.Suggestion);

    public string DominantStyleLabel =>
        (DesuMasuCount, DaDearuCount) switch
        {
            (0, 0) => "未判定",
            ( >= 2, >= 2) => $"混在 (敬体:{DesuMasuCount} / 常体:{DaDearuCount})",
            var (d, p) when d >= p => "です・ます調（敬体）",
            _ => "だ・である調（常体）"
        };
}

/// <summary>
/// Built-in offline Japanese/English proofreading and style-checking engine for KanoAyu Word.
/// </summary>
public static class ProofreadingService
{
    private readonly record struct FixedRule(
        string Pattern,
        string Replace,
        ProofreadRuleKind Rule,
        ProofreadSeverityKind Severity,
        string Message,
        bool WordBoundary = false);

    private static readonly FixedRule[] FixedRules =
    {
        // Redundant expressions (二重表現・冗長表現)
        new("まず最初に", "最初に", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「まず」と「最初」が重複しています。"),
        new("一番最初", "最初", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「一番」と「最初」が重複しています。"),
        new("あらかじめ予約", "予約", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「あらかじめ」と「予約」が重複しています。"),
        new("過半数を超える", "過半数に達する", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「過半数」に「超える」の意味が含まれています。"),
        new("後で後悔", "後悔", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「後で」と「後悔」が重複しています。"),
        new("元旦の朝", "元旦", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Warning, "「元旦」は元日の朝を指すため意味が重複しています。"),
        new("頭痛が痛い", "頭が痛い", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Error, "「頭痛」と「痛い」が重複しています。"),
        new("馬から落馬", "落馬", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Error, "「馬」と「落馬」が重複しています。"),
        new("違和感を感じる", "違和感を覚える", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "「感じ」が重複しています。「違和感を覚える」等への言い換えを推奨します。"),
        new("犯罪を犯す", "罪を犯す", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "「犯」の字が重複しています。「罪を犯す」を推奨します。"),
        new("被害を被る", "被害を受ける", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "同じ音の重なりを避け「被害を受ける」を推奨します。"),
        new("行うことができる", "行える", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "冗長な表現です。可能表現で簡潔にできます。"),
        new("することができる", "できる", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "冗長な表現です。「できる」で簡潔になります。"),
        new("ことができます", "できます", ProofreadRuleKind.RedundantExpr, ProofreadSeverityKind.Suggestion, "冗長な表現です。「できます」で簡潔になります。"),

        // Ra-nuki kotoba (ら抜き言葉)
        new("見れる", "見られる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("見れます", "見られます", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("食べれる", "食べられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("食べれます", "食べられます", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("着れる", "着られる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("出れる", "出られる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("寝れる", "寝られる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("来れる", "来られる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("来れます", "来られます", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("起きれる", "起きられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("考えれる", "考えられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("覚えれる", "覚えられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("調べれる", "調べられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("決めれる", "決められる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("開けれる", "開けられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),
        new("続けれる", "続けられる", ProofreadRuleKind.RaNuki, ProofreadSeverityKind.Warning, "「ら抜き言葉」の可能性があります。"),

        // Common Japanese typos, homophones, & katakana mistakes
        new("以外と", "意外と", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "漢字変換ミスの可能性があります（「意外」）。"),
        new("確立が高い", "確率が高い", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "漢字変換ミスの可能性があります（「確率」）。"),
        new("確立が低い", "確率が低い", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "漢字変換ミスの可能性があります（「確率」）。"),
        new("的を得る", "的を射る", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "慣用句は本来「的を射る」（または「当を得る」）が推奨されます。"),
        new("的を得た", "的を射た", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "慣用句は本来「的を射た」（または「当を得た」）が推奨されます。"),
        new("汚名挽回", "汚名返上", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "意味が矛盾するため「汚名返上」または「名誉挽回」を推奨します。"),
        new("シュミレーション", "シミュレーション", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "カタカナ表記ミス（正: シミュレーション）の可能性があります。"),
        new("コミニュケーション", "コミュニケーション", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "カタカナ表記ミス（正: コミュニケーション）の可能性があります。"),
        new("コミニケーション", "コミュニケーション", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "カタカナ表記ミス（正: コミュニケーション）の可能性があります。"),
        new("ふいんき", "雰囲気", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "「雰囲気（ふんいき）」の入力ミスの可能性があります。"),
        new("こんにちわ", "こんにちは", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "現代仮名遣いでは「こんにちは」が標準的です。"),
        new("こんばんわ", "こんばんは", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "現代仮名遣いでは「こんばんは」が標準的です。"),
        new("見ずらい", "見づらい", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "仮名遣いは「〜づらい」が推奨されます。"),
        new("使いずらい", "使いづらい", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "仮名遣いは「〜づらい」が推奨されます。"),
        new("分かりずらい", "分かりづらい", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Warning, "仮名遣いは「〜づらい」が推奨されます。"),
        new("とういう", "という", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "入力ミスの可能性があります（「という」）。"),
        new("ありがとうごさいます", "ありがとうございます", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "濁点抜けの可能性があります。"),
        new("お願します", "お願いします", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Error, "送り仮名抜けの可能性があります（「お願いします」）。"),
        new("づつ", "ずつ", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Suggestion, "現代仮名遣いでは「ずつ」が標準的です。"),
        new("すいません", "すみません", ProofreadRuleKind.TypoAndKanji, ProofreadSeverityKind.Suggestion, "文章表現としては「すみません」がより丁寧です。"),

        // English common typos
        new("teh", "the", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("recieve", "receive", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("seperate", "separate", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("occured", "occurred", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("definately", "definitely", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("accomodate", "accommodate", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("untill", "until", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("wiht", "with", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("becuase", "because", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("enviroment", "environment", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("goverment", "government", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("managment", "management", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("developement", "development", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("performace", "performance", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("docuemnt", "document", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("microsft", "Microsoft", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true),
        new("windwos", "Windows", ProofreadRuleKind.EnglishTypo, ProofreadSeverityKind.Error, "英単語スペルミスの可能性があります。", true)
    };

    private static readonly Regex DupPunctRx = new(@"(。。|、、)", RegexOptions.Compiled);
    private static readonly Regex DupParticleRx = new(@"(?<=[\u4E00-\u9FFF\u30A0-\u30FF])(が|を|に|で|の|と)\1(?![\u3041-\u3096])", RegexOptions.Compiled);
    private static readonly Regex DupEnWordRx = new(@"\b([A-Za-z]{2,})\s+\1\b", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex SpaceBeforePunctRx = new(@"[ 　]+([、。])", RegexOptions.Compiled);
    private static readonly Regex MultiSpaceRx = new(@"( {2,}|　{2,})", RegexOptions.Compiled);
    private static readonly Regex FullWidthAlphaNumRx = new(@"[Ａ-Ｚａ-ｚ０-９]{2,}", RegexOptions.Compiled);
    private static readonly Regex SentenceSplitRx = new(@"[^。！？\n]+(?:[。！？]|$)", RegexOptions.Compiled);
    private static readonly Regex DesuMasuEndRx = new(@"(?:でしょう|でした|ました|ません|です|ます)(?=[。！？]|$)", RegexOptions.Compiled);
    private static readonly Regex DaDearuEndRx = new(@"(?:であった|である|だった|(?:[^でまに]|^)だ)(?=[。！？]|$)", RegexOptions.Compiled);

    public static ProofreadReportModel Analyze(WordDocumentModel doc, ProofreadOptions? options = null)
    {
        options ??= new ProofreadOptions();
        var report = new ProofreadReportModel();
        if (doc == null) return report;

        var jpPunctMarks = new List<(int BlockIdx, int ParaNum, int Index, string Text)>();
        var westPunctMarks = new List<(int BlockIdx, int ParaNum, int Index, string Text)>();
        var styleHits = new List<(int BlockIdx, int ParaNum, int Index, int Length, string Matched, bool IsDesuMasu)>();

        int paraNum = 0;
        for (int bIdx = 0; bIdx < doc.Blocks.Count; bIdx++)
        {
            if (doc.Blocks[bIdx] is not WordParagraphModel para) continue;

            paraNum++;
            string text = para.FullText;
            report.TotalChars += text.Length;
            report.NonSpaceChars += text.Count(c => !char.IsWhiteSpace(c));

            if (string.IsNullOrWhiteSpace(text)) continue;

            report.ParagraphCount++;
            foreach (Match sm in SentenceSplitRx.Matches(text))
            {
                if (!string.IsNullOrWhiteSpace(sm.Value)) report.SentenceCount++;
            }

            CheckFixedRules(bIdx, paraNum, text, options, report.Issues);
            CheckDuplicates(bIdx, paraNum, text, options, report.Issues);
            CheckSpaceAndPunct(bIdx, paraNum, text, options, report.Issues, jpPunctMarks, westPunctMarks);
            CheckBrackets(bIdx, paraNum, text, options, report.Issues);
            CheckLongSentences(bIdx, paraNum, text, options, report.Issues);
            CollectStyleMarkers(bIdx, paraNum, para, text, report, styleHits);
        }

        AppendMixedPunctIssues(jpPunctMarks, westPunctMarks, options, report.Issues);
        AppendStyleMixIssues(styleHits, report.DesuMasuCount, report.DaDearuCount, options, report.Issues);

        report.ReadMinutes = Math.Max(0.1, Math.Round(report.NonSpaceChars / 500.0, 1));
        report.Issues = report.Issues
            .OrderBy(i => i.ParagraphNumber)
            .ThenBy(i => i.StartIndex)
            .ThenBy(i => (int)i.Severity)
            .ToList();
        return report;
    }

    public static bool ApplyFix(WordDocumentModel doc, ProofreadIssueModel issue)
    {
        if (doc == null || issue == null || !issue.CanAutoFix) return false;
        if (issue.BlockIndex < 0 || issue.BlockIndex >= doc.Blocks.Count) return false;
        if (doc.Blocks[issue.BlockIndex] is not WordParagraphModel para) return false;

        string full = para.FullText;
        if (issue.StartIndex < 0 || issue.Length <= 0 || issue.StartIndex + issue.Length > full.Length) return false;
        if (!string.Equals(full.Substring(issue.StartIndex, issue.Length), issue.MatchedText, StringComparison.Ordinal)) return false;

        return SpliceParagraphRuns(para, issue.StartIndex, issue.Length, issue.SuggestedText);
    }

    public static int ApplyAllFixes(WordDocumentModel doc, ProofreadOptions? options = null)
    {
        ProofreadReportModel report = Analyze(doc, options);
        int fixedCount = 0;

        foreach (IGrouping<int, ProofreadIssueModel> grp in report.Issues.Where(i => i.CanAutoFix).GroupBy(i => i.BlockIndex))
        {
            var nonOverlapping = SelectNonOverlapping(grp);
            foreach (ProofreadIssueModel issue in nonOverlapping.OrderByDescending(i => i.StartIndex))
            {
                if (ApplyFix(doc, issue)) fixedCount++;
            }
        }

        return fixedCount;
    }

    private static List<ProofreadIssueModel> SelectNonOverlapping(IEnumerable<ProofreadIssueModel> group)
    {
        var sorted = group
            .OrderBy(i => i.StartIndex)
            .ThenBy(i => (int)i.Severity)
            .ThenByDescending(i => i.Length)
            .ToList();

        var accepted = new List<ProofreadIssueModel>();
        int occupiedEnd = -1;
        foreach (ProofreadIssueModel item in sorted)
        {
            if (item.StartIndex < occupiedEnd) continue;
            accepted.Add(item);
            occupiedEnd = item.StartIndex + item.Length;
        }

        return accepted;
    }

    private static bool SpliceParagraphRuns(WordParagraphModel para, int start, int length, string replacement)
    {
        if (para.Runs.Count == 0) return false;

        int end = start + length;
        int cursor = 0;
        var updated = new List<WordRunModel>(para.Runs.Count);

        foreach (WordRunModel run in para.Runs)
        {
            string seg = GetRunText(run);
            int runStart = cursor;
            int runEnd = cursor + seg.Length;
            cursor = runEnd;

            if (runEnd <= start || runStart >= end || run.IsTab || run.IsLineBreak)
            {
                updated.Add(run);
                continue;
            }

            int localStart = Math.Max(0, start - runStart);
            int localEnd = Math.Min(seg.Length, end - runStart);
            string prefix = seg[..localStart];
            string suffix = seg[localEnd..];
            string insertText = runStart <= start ? replacement : string.Empty;
            run.Text = prefix + insertText + suffix;

            if (!string.IsNullOrEmpty(run.Text) || run.InlineImage != null || run.IsPageBreak)
            {
                updated.Add(run);
            }
        }

        if (updated.Count == 0) updated.Add(new WordRunModel { Text = string.Empty });
        para.Runs = updated;
        return true;
    }

    private static string GetRunText(WordRunModel run) =>
        run.IsTab ? "\t" : (run.IsLineBreak ? "\n" : run.Text);

    private static void CheckFixedRules(
        int bIdx,
        int paraNum,
        string text,
        ProofreadOptions opts,
        List<ProofreadIssueModel> issues)
    {
        foreach (FixedRule rule in FixedRules)
        {
            if (opts.DisabledRules.Contains(rule.Rule)) continue;

            if (!rule.WordBoundary)
            {
                ScanLiteralMatches(bIdx, paraNum, text, rule, issues);
                continue;
            }

            Regex rx = new($@"\b{Regex.Escape(rule.Pattern)}\b", RegexOptions.IgnoreCase);
            foreach (Match m in rx.Matches(text))
            {
                issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, rule.Replace, rule.Rule, rule.Severity, rule.Message, text));
            }
        }
    }

    private static void ScanLiteralMatches(int bIdx, int paraNum, string text, FixedRule rule, List<ProofreadIssueModel> issues)
    {
        int idx = 0;
        while ((idx = text.IndexOf(rule.Pattern, idx, StringComparison.Ordinal)) >= 0)
        {
            issues.Add(BuildIssue(bIdx, paraNum, idx, rule.Pattern.Length, rule.Pattern, rule.Replace, rule.Rule, rule.Severity, rule.Message, text));
            idx += rule.Pattern.Length;
        }
    }

    private static void CheckDuplicates(int bIdx, int paraNum, string text, ProofreadOptions opts, List<ProofreadIssueModel> issues)
    {
        if (opts.DisabledRules.Contains(ProofreadRuleKind.DuplicateWord)) return;

        foreach (Match m in DupPunctRx.Matches(text))
        {
            string fixedVal = m.Value[..1];
            issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, fixedVal, ProofreadRuleKind.DuplicateWord, ProofreadSeverityKind.Error, "句読点が連続しています。", text));
        }

        foreach (Match m in DupParticleRx.Matches(text))
        {
            string fixedVal = m.Groups[1].Value;
            issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, fixedVal, ProofreadRuleKind.DuplicateWord, ProofreadSeverityKind.Error, $"助詞「{fixedVal}」が重複しています。", text));
        }

        foreach (Match m in DupEnWordRx.Matches(text))
        {
            string fixedVal = m.Groups[1].Value;
            issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, fixedVal, ProofreadRuleKind.DuplicateWord, ProofreadSeverityKind.Error, $"英単語「{fixedVal}」が連続しています。", text));
        }
    }

    private static void CheckSpaceAndPunct(
        int bIdx,
        int paraNum,
        string text,
        ProofreadOptions opts,
        List<ProofreadIssueModel> issues,
        List<(int BlockIdx, int ParaNum, int Index, string Text)> jpMarks,
        List<(int BlockIdx, int ParaNum, int Index, string Text)> westMarks)
    {
        if (!opts.DisabledRules.Contains(ProofreadRuleKind.Punctuation))
        {
            foreach (Match m in SpaceBeforePunctRx.Matches(text))
            {
                issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, m.Groups[1].Value, ProofreadRuleKind.Punctuation, ProofreadSeverityKind.Warning, "句読点の直前に不要な空白が入っています。", text));
            }

            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] is '、' or '。') jpMarks.Add((bIdx, paraNum, i, text[i].ToString()));
                else if (text[i] is '，' or '．') westMarks.Add((bIdx, paraNum, i, text[i].ToString()));
            }
        }

        if (opts.DisabledRules.Contains(ProofreadRuleKind.SpacingAndWidth)) return;

        foreach (Match m in MultiSpaceRx.Matches(text))
        {
            string single = m.Value[..1];
            issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, single, ProofreadRuleKind.SpacingAndWidth, ProofreadSeverityKind.Suggestion, "連続した空白が2つ以上あります。", text));
        }

        foreach (Match m in FullWidthAlphaNumRx.Matches(text))
        {
            string half = ToHalfWidth(m.Value);
            issues.Add(BuildIssue(bIdx, paraNum, m.Index, m.Length, m.Value, half, ProofreadRuleKind.SpacingAndWidth, ProofreadSeverityKind.Suggestion, "全角英数字は半角への統一が推奨されます。", text));
        }
    }

    private static void AppendMixedPunctIssues(
        List<(int BlockIdx, int ParaNum, int Index, string Text)> jpMarks,
        List<(int BlockIdx, int ParaNum, int Index, string Text)> westMarks,
        ProofreadOptions opts,
        List<ProofreadIssueModel> issues)
    {
        if (opts.DisabledRules.Contains(ProofreadRuleKind.Punctuation)) return;
        if (jpMarks.Count == 0 || westMarks.Count == 0) return;

        bool jpDominant = jpMarks.Count >= westMarks.Count;
        var minority = jpDominant ? westMarks : jpMarks;

        foreach (var item in minority)
        {
            string replace = jpDominant
                ? (item.Text == "，" ? "、" : "。")
                : (item.Text == "、" ? "，" : "．");
            issues.Add(new ProofreadIssueModel
            {
                BlockIndex = item.BlockIdx,
                ParagraphNumber = item.ParaNum,
                StartIndex = item.Index,
                Length = 1,
                MatchedText = item.Text,
                SuggestedText = replace,
                RuleKind = ProofreadRuleKind.Punctuation,
                Severity = ProofreadSeverityKind.Warning,
                CategoryLabel = GetRuleCategory(ProofreadRuleKind.Punctuation),
                Message = "句読点表記（「、。」と「，．」）が混在しています。",
                ContextSnippet = $"「{item.Text}」→「{replace}」"
            });
        }
    }

    private static void CheckBrackets(int bIdx, int paraNum, string text, ProofreadOptions opts, List<ProofreadIssueModel> issues)
    {
        if (opts.DisabledRules.Contains(ProofreadRuleKind.BracketMismatch)) return;

        var stack = new Stack<(char Open, int Index)>();
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch is '「' or '『' or '（' or '(' or '【' or '[')
            {
                stack.Push((ch, i));
                continue;
            }

            char expectedOpen = ch switch
            {
                '」' => '「',
                '』' => '『',
                '）' => '（',
                ')' => '(',
                '】' => '【',
                ']' => '[',
                _ => '\0'
            };

            if (expectedOpen == '\0') continue;

            if (stack.Count == 0 || stack.Peek().Open != expectedOpen)
            {
                issues.Add(BuildIssue(bIdx, paraNum, i, 1, ch.ToString(), string.Empty, ProofreadRuleKind.BracketMismatch, ProofreadSeverityKind.Error, $"閉じ括弧「{ch}」に対応する開き括弧が見つかりません。", text));
            }
            else
            {
                stack.Pop();
            }
        }

        while (stack.Count > 0)
        {
            var (openCh, pos) = stack.Pop();
            issues.Add(BuildIssue(bIdx, paraNum, pos, 1, openCh.ToString(), string.Empty, ProofreadRuleKind.BracketMismatch, ProofreadSeverityKind.Error, $"開き括弧「{openCh}」が閉じられていません。", text));
        }
    }

    private static void CheckLongSentences(int bIdx, int paraNum, string text, ProofreadOptions opts, List<ProofreadIssueModel> issues)
    {
        if (opts.DisabledRules.Contains(ProofreadRuleKind.LongSentence)) return;

        int limit = Math.Max(40, opts.LongSentenceLimit);
        foreach (Match m in SentenceSplitRx.Matches(text))
        {
            string sentence = m.Value.Trim();
            if (sentence.Length <= limit) continue;

            string snippet = sentence.Length > 28 ? sentence[..28] + "…" : sentence;
            issues.Add(new ProofreadIssueModel
            {
                BlockIndex = bIdx,
                ParagraphNumber = paraNum,
                StartIndex = m.Index,
                Length = Math.Min(20, m.Length),
                MatchedText = snippet,
                SuggestedText = string.Empty,
                RuleKind = ProofreadRuleKind.LongSentence,
                Severity = ProofreadSeverityKind.Suggestion,
                CategoryLabel = GetRuleCategory(ProofreadRuleKind.LongSentence),
                Message = $"1文が長めです（{sentence.Length}文字）。{limit}文字以下で区切ると読みやすくなります。",
                ContextSnippet = snippet
            });
        }
    }

    private static void CollectStyleMarkers(
        int bIdx,
        int paraNum,
        WordParagraphModel para,
        string text,
        ProofreadReportModel report,
        List<(int BlockIdx, int ParaNum, int Index, int Length, string Matched, bool IsDesuMasu)> hits)
    {
        if (para.HeadingLevel != HeadingLevelKind.None) return;

        foreach (Match m in DesuMasuEndRx.Matches(text))
        {
            report.DesuMasuCount++;
            hits.Add((bIdx, paraNum, m.Index, m.Length, m.Value, true));
        }

        foreach (Match m in DaDearuEndRx.Matches(text))
        {
            string val = m.Value.Length > 1 && m.Value.EndsWith("だ", StringComparison.Ordinal) && m.Value != "だった"
                ? "だ"
                : m.Value;
            int offset = m.Index + (m.Value.Length - val.Length);
            report.DaDearuCount++;
            hits.Add((bIdx, paraNum, offset, val.Length, val, false));
        }
    }

    private static void AppendStyleMixIssues(
        List<(int BlockIdx, int ParaNum, int Index, int Length, string Matched, bool IsDesuMasu)> hits,
        int desuCount,
        int daCount,
        ProofreadOptions opts,
        List<ProofreadIssueModel> issues)
    {
        if (opts.DisabledRules.Contains(ProofreadRuleKind.StyleMix)) return;
        if (desuCount < 2 || daCount < 2) return;

        bool desuMajority = desuCount >= daCount;
        string targetStyle = desuMajority ? "です・ます調" : "だ・である調";

        foreach (var hit in hits.Where(h => h.IsDesuMasu != desuMajority))
        {
            issues.Add(new ProofreadIssueModel
            {
                BlockIndex = hit.BlockIdx,
                ParagraphNumber = hit.ParaNum,
                StartIndex = hit.Index,
                Length = hit.Length,
                MatchedText = hit.Matched,
                SuggestedText = string.Empty,
                RuleKind = ProofreadRuleKind.StyleMix,
                Severity = ProofreadSeverityKind.Warning,
                CategoryLabel = GetRuleCategory(ProofreadRuleKind.StyleMix),
                Message = $"文体（「です・ます」と「だ・である」）が混在しています。全体の「{targetStyle}」への統一を推奨します。",
                ContextSnippet = $"…{hit.Matched}"
            });
        }
    }

    private static ProofreadIssueModel BuildIssue(
        int bIdx,
        int paraNum,
        int start,
        int length,
        string matched,
        string replace,
        ProofreadRuleKind rule,
        ProofreadSeverityKind severity,
        string msg,
        string fullText)
    {
        return new ProofreadIssueModel
        {
            BlockIndex = bIdx,
            ParagraphNumber = paraNum,
            StartIndex = start,
            Length = length,
            MatchedText = matched,
            SuggestedText = replace,
            RuleKind = rule,
            Severity = severity,
            CategoryLabel = GetRuleCategory(rule),
            Message = msg,
            ContextSnippet = BuildSnippet(fullText, start, length)
        };
    }

    private static string BuildSnippet(string fullText, int start, int length)
    {
        int s = Math.Max(0, start - 8);
        int e = Math.Min(fullText.Length, start + length + 8);
        string core = fullText[s..e].Replace('\n', ' ').Replace('\t', ' ');
        return $"{(s > 0 ? "…" : "")}{core}{(e < fullText.Length ? "…" : "")}";
    }

    private static string ToHalfWidth(string input)
    {
        var sb = new StringBuilder(input.Length);
        foreach (char c in input)
        {
            if (c is >= 'Ａ' and <= 'Ｚ') sb.Append((char)(c - 'Ａ' + 'A'));
            else if (c is >= 'ａ' and <= 'ｚ') sb.Append((char)(c - 'ａ' + 'a'));
            else if (c is >= '０' and <= '９') sb.Append((char)(c - '０' + '0'));
            else sb.Append(c);
        }

        return sb.ToString();
    }

    private static string GetRuleCategory(ProofreadRuleKind rule) => rule switch
    {
        ProofreadRuleKind.DuplicateWord => "重複・連続",
        ProofreadRuleKind.RedundantExpr => "二重・冗長表現",
        ProofreadRuleKind.RaNuki => "ら抜き言葉",
        ProofreadRuleKind.TypoAndKanji => "誤字・表記揺れ",
        ProofreadRuleKind.StyleMix => "文体不統一",
        ProofreadRuleKind.Punctuation => "句読点",
        ProofreadRuleKind.BracketMismatch => "括弧の対応",
        ProofreadRuleKind.SpacingAndWidth => "空白・全角英数",
        ProofreadRuleKind.LongSentence => "長文チェック",
        ProofreadRuleKind.EnglishTypo => "英文スペルミス",
        _ => "校正"
    };
}
