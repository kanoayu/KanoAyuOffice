using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using KanoAyuOffice.Core.Excel.Formula;

namespace KanoAyuOffice.UI.Controls;

public partial class InsertFunctionDialog : Window
{
    private sealed record CategoryOption(string Label, FunctionCategoryKind? Category);

    public string SelectedFormulaStub { get; private set; } = string.Empty;

    public InsertFunctionDialog()
    {
        InitializeComponent();
        InitCategories();
        RefreshList();
        Loaded += (_, _) => SearchBox.Focus();
    }

    private void InitCategories()
    {
        var items = new List<CategoryOption>
        {
            new("すべて表示", null),
            new("検索/行列・動的配列", FunctionCategoryKind.LookupAndArray),
            new("論理・LAMBDA", FunctionCategoryKind.LogicalAndLambda),
            new("数学/三角", FunctionCategoryKind.MathAndTrig),
            new("統計", FunctionCategoryKind.Statistical),
            new("文字列操作", FunctionCategoryKind.Text),
            new("日付/時刻", FunctionCategoryKind.DateAndTime),
            new("財務", FunctionCategoryKind.Financial),
            new("データベース", FunctionCategoryKind.Database),
            new("エンジニアリング", FunctionCategoryKind.Engineering),
            new("情報", FunctionCategoryKind.Information)
        };

        CategoryCombo.ItemsSource = items;
        CategoryCombo.DisplayMemberPath = nameof(CategoryOption.Label);
        CategoryCombo.SelectedIndex = 0;
    }

    private void OnFilterChanged(object sender, EventArgs e) => RefreshList();

    private void RefreshList()
    {
        var cat = (CategoryCombo.SelectedItem as CategoryOption)?.Category;
        var results = FunctionCatalog.Search(SearchBox?.Text, cat).ToList();
        FunctionListBox.ItemsSource = results;
        if (results.Count > 0)
        {
            FunctionListBox.SelectedIndex = 0;
        }
        else
        {
            SyntaxText.Text = string.Empty;
            DescText.Text = "該当する関数がありません。";
        }
    }

    private void OnSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (FunctionListBox.SelectedItem is FunctionMetadata meta)
        {
            SyntaxText.Text = meta.Syntax;
            DescText.Text = meta.Description;
        }
    }

    private void OnFunctionDoubleClick(object sender, MouseButtonEventArgs e) => ConfirmSelection();
    private void OnOkClick(object sender, RoutedEventArgs e) => ConfirmSelection();
    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;

    private void ConfirmSelection()
    {
        if (FunctionListBox.SelectedItem is FunctionMetadata meta)
        {
            SelectedFormulaStub = $"={meta.Name}()";
            DialogResult = true;
        }
    }
}
