using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Data;
using System.Windows.Markup;

namespace ExcelTurboRunner.UI;

public sealed class LocalizationService : INotifyPropertyChanged
{
    private static readonly Lazy<LocalizationService> Current = new(() => new());
    public static LocalizationService Instance => Current.Value;
    private static readonly string Settings = Path.Combine(Environment.GetFolderPath(
        Environment.SpecialFolder.LocalApplicationData), "ExcelTurboRunner", "settings.json");
    private readonly ResourceDictionary _zh = Load("zh-CN"), _en = Load("en-US");
    private readonly Dictionary<string,string> _labels;
    private readonly KeyValuePair<string,string>[] _parts;
    private ResourceDictionary? _active;
    public bool English => _active == _en;
    public event PropertyChangedEventHandler? PropertyChanged;

    private LocalizationService()
    {
        _labels = new(StringComparer.Ordinal);
        foreach (string key in _zh.Keys)
            _labels[(string)_zh[key]] = (string)_en[key];
        _parts = _labels.OrderByDescending(p => p.Key.Length).ToArray();
    }

    private static ResourceDictionary Load(string locale) => new()
    {
        Source = new Uri($"/ExcelTurboRunner;component/Resources/Strings.{locale}.xaml",UriKind.Relative)
    };

    public void Initialize()
    {
        bool english = !CultureInfo.CurrentUICulture.Name.StartsWith("zh",StringComparison.OrdinalIgnoreCase);
        try
        {
            if (File.Exists(Settings))
            {
                using var data = JsonDocument.Parse(File.ReadAllBytes(Settings));
                if (data.RootElement.ValueKind == JsonValueKind.Object &&
                    data.RootElement.TryGetProperty("language", out var lang) && lang.ValueKind == JsonValueKind.String)
                    english = lang.GetString() switch { "en-US"=>true, "zh-CN"=>false, _=>english };
            }
        }
        catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException)
        { System.Diagnostics.Trace.TraceWarning(ex.Message); }
        Apply(english);
    }

    private void Apply(bool english)
    {
        var merged = Application.Current.Resources.MergedDictionaries;
        var next = english ? _en : _zh;
        if (_active == null) merged.Add(next);
        else merged[merged.IndexOf(_active)] = next;
        _active = next;
        PropertyChanged?.Invoke(this,new(nameof(English)));
    }

    public void Toggle()
    {
        Apply(!English);
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Settings)!);
            File.WriteAllText(Settings, JsonSerializer.Serialize(new {language=English?"en-US":"zh-CN"}));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        { MessageBox.Show(Get("PreferenceError") + Environment.NewLine + ex.Message, "ExcelTurboRunner"); }
    }

    public static string Get(string key) => (string)(Instance._active ?? Instance._zh)[key];

    // Domain values and the audit trail keep their original language.
    public static string Display(string source, string field = "")
    {
        if (!Instance.English || source.Length == 0) return source;
        if (field is "Sub.Name" or "Sub.ModuleName" or "Caption" or "ActiveMacro.Caption")
            return source is "内置计算" or "⚡ [全表公式重算] (不运行宏)" ? Instance._labels[source] : source;
        if (field is "FileName" or "FileDetail" && source is not ("拖入 Excel 工作簿" or "支持 .xlsm / .xlsb / .xlsx 文件，原文件只读")) return source;
        if (Instance._labels.TryGetValue(source,out var exact)) return exact;
        if (field == "Warning") return source.Replace("[预警: 缺少表 ","[Missing sheets: ");
        if (field == "Message" && (source.Contains("WM_") || source.Contains("Exception:") || source.Contains("  ·  ="))) return source;
        if (field == "Message" && source.StartsWith('[')) return source;
        int end = source.IndexOf(@":\",StringComparison.Ordinal);
        string tail = end > 0 ? source[(end-1)..] : "";
        string text = end > 0 ? source[..(end-1)] : source;
        foreach (var pair in Instance._parts)
            text = text.Replace(pair.Key,pair.Value,StringComparison.Ordinal);
        foreach (var noun in new[] { "cores", "threads", "steps", "blocks", "levels", "workers", "warnings", "calls" })
        {
            if (!text.Contains("1 " + noun, StringComparison.Ordinal)) continue;
            text = System.Text.RegularExpressions.Regex.Replace(text, @"\b1 " + noun + @"\b", "1 " + noun[..^1],
                System.Text.RegularExpressions.RegexOptions.NonBacktracking);
        }
        return text + tail;
    }
}

// Bind to language as well as data. Switching dictionaries must not change the
// selected VBA procedure, rerun inspection or rewrite the engine's messages.
public sealed class LocalExtension(string path) : MarkupExtension, IMultiValueConverter
{
    public override object ProvideValue(IServiceProvider serviceProvider)
    {
        var binding = new MultiBinding { Converter=this, Mode=BindingMode.OneWay };
        binding.Bindings.Add(new Binding(path));
        binding.Bindings.Add(new Binding(nameof(LocalizationService.English)) { Source=LocalizationService.Instance });
        return binding.ProvideValue(serviceProvider);
    }
    public object Convert(object[] values,Type type,object parameter,CultureInfo culture) =>
        values[0] is string value ? LocalizationService.Display(value,path) : "";
    public object[] ConvertBack(object value,Type[] types,object parameter,CultureInfo culture) =>
        throw new NotSupportedException();
}
