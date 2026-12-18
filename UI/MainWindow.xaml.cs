using System.Collections.Specialized;
using System.ComponentModel;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace ExcelTurboRunner.UI;

public partial class MainWindow : Window
{
    internal MainViewModel Model { get; }
    private bool _closing, _canClose, _scrollPending;

    public MainWindow(MainViewModel model)
    {
        Model = model;
        if (Application.Current == null || Application.Current.TryFindResource("Browse") == null)
            Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("/ExcelTurboRunner;component/Resources/Strings.zh-CN.xaml", UriKind.Relative) });
        InitializeComponent();
        DataContext = model;
        Width = Math.Min(Width, SystemParameters.WorkArea.Width);
        Height = Math.Min(Height, SystemParameters.WorkArea.Height);
        model.PropertyChanged += ModelChanged;
        model.Logs.CollectionChanged += ScrollLog;
        RenderCode();
        Closed += (_, _) =>
        {
            model.PropertyChanged -= ModelChanged;
            model.Logs.CollectionChanged -= ScrollLog;
        };
    }

    private void ToggleLanguage(object sender, RoutedEventArgs e)
    {
        LocalizationService.Instance.Toggle();
        RenderCode();
    }

    private void ScrollLog(object? sender, NotifyCollectionChangedEventArgs e)
    {
        if (_scrollPending || e.Action != NotifyCollectionChangedAction.Add) return;
        // 让 ItemsControl 先收到集合变更，避免 ScrollIntoView 在通知期间触发嵌套布局。
        _scrollPending = true;
        Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
        {
            _scrollPending = false;
            if (!_closing && Model.Logs.Count != 0)
                ConsoleLog.ScrollIntoView(Model.Logs[^1]);
        });
    }

    private void ModelChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(Model.Preview)) RenderCode();
    }

    private static string? DroppedPath(DragEventArgs e) =>
        e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } paths &&
        MainViewModel.Accepts(paths[0]) ? paths[0] : null;

    private void DragFile(object sender, DragEventArgs e)
    {
        e.Effects = Model.Editable && DroppedPath(e) != null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void DropFile(object sender, DragEventArgs e)
    {
        e.Handled = true;
        if (Model.Editable && DroppedPath(e) is string path)
            await Model.LoadAsync(path);
        else Model.Write("请在空闲时拖入一个 .xlsm、.xlsb 或 .xlsx 文件。", "错误");
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.O && Model.BrowseCommand.CanExecute(null))
        {
            e.Handled = true;
            Model.BrowseCommand.Execute(null);
        }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.F)
        {
            e.Handled = true;
            SearchBox.Focus();
            SearchBox.SelectAll();
        }
        base.OnPreviewKeyDown(e);
    }

    private void CopyCode(object sender, RoutedEventArgs e)
    {
        if (Model.ActiveMacro == null) return;
        try
        {
            Clipboard.SetText((Model.ActiveMacro?.IsFormula == true ? LocalizationService.Display(Model.Preview) : Model.Preview).ReplaceLineEndings());
            Model.Write("已复制预览内容。");
        }
        catch (System.Runtime.InteropServices.COMException ex) { Model.Write(Core.Engine.ExceptionDetails.Describe(ex), "错误"); }
    }

    private static readonly Regex Tokens = new(
        @"""(?:""""|[^""])*""|'[^\n]*|\bRem\b[^\n]*|\b(?:Public|Private|Sub|End|Dim|As|Long|Integer|Double|String|Boolean|Object|Set|For|Each|In|To|Step|Next|If|Then|ElseIf|Else|True|False|With|Loop|Do|While|Exit|Call|On|Error|Resume|Select|Case|ByVal|ByRef|Nothing|GoalSeek)\b|\b\d+(\.\d+)?\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.NonBacktracking);

    private static SolidColorBrush ColorBrush(byte r, byte g, byte b)
    {
        var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
        brush.Freeze();
        return brush;
    }
    private static readonly Brush Comment = ColorBrush(46, 112, 78), Keyword = ColorBrush(107, 57, 158),
        Literal = ColorBrush(165, 68, 10), Numeric = ColorBrush(17, 88, 149);

    private void RenderCode()
    {
        string source = Model.ActiveMacro?.IsFormula == true ? LocalizationService.Display(Model.Preview) : Model.Preview;
        var lines = source.Split('\n');
        Numbers.Text = Model.ActiveMacro == null || Model.ActiveMacro.IsFormula ? "" :
            string.Join("\n", Enumerable.Range(Model.ActiveMacro.Sub.StartLine, lines.Length));
        var paragraph = new Paragraph { Margin = new Thickness(0), LineHeight = 22, LineStackingStrategy = LineStackingStrategy.BlockLineHeight };
        if (source.Length > 80000 || Model.ActiveMacro?.IsFormula==true)
            paragraph.Inlines.Add(new Run(source));
        else
        {
            int start = 0;
            foreach (Match token in Tokens.Matches(source))
            {
                if (token.Index > start) paragraph.Inlines.Add(new Run(source[start..token.Index]));
                string value = token.Value;
                Brush color = value[0] switch
                {
                    '\'' => Comment,
                    '"' => Literal,
                    >= '0' and <= '9' => Numeric,
                    _ => value.StartsWith("Rem", StringComparison.OrdinalIgnoreCase) ? Comment : Keyword
                };
                paragraph.Inlines.Add(new Run(value) { Foreground = color });
                start = token.Index + token.Length;
            }
            if (start < source.Length) paragraph.Inlines.Add(new Run(source[start..]));
        }
        SourceBox.Document = new FlowDocument(paragraph)
        {
            PagePadding = new Thickness(14, 14, 12, 6),
            PageWidth = Math.Clamp(lines.Max(s => s.Sum(c => c == '\t' ? 48.0 : c < 128 ? 8.2 : 14)) + 48, 480, 900000),
            ColumnWidth = 1000000
        };
        SourceBox.ScrollToHome();
    }

    private void ScrollCode(object sender, ScrollChangedEventArgs e)
        => Numbers.RenderTransform = new TranslateTransform(0, -e.VerticalOffset);

    protected override async void OnClosing(CancelEventArgs e)
    {
        base.OnClosing(e);
        if (_canClose || e.Cancel) return;
        e.Cancel = true;
        if (_closing) return;
        _closing = true;
        IsEnabled = false;
        await Dispatcher.Yield(DispatcherPriority.Background);
        try { await Model.DisposeAsync().AsTask().WaitAsync(TimeSpan.FromSeconds(5)); }
        catch (Exception ex) { System.Diagnostics.Trace.TraceError(ex.ToString()); }
        finally
        {
            if (Application.Current is App app) app.WorkerJob.Dispose();
            _canClose = true;
            Close();
        }
    }
}
