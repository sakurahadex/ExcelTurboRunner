namespace ExcelTurboRunner.Core.Engine;

internal static class ExceptionDetails
{
    internal static string Describe(Exception error)
    {
        var parts = new List<string>();
        static string Format(Exception e) => $"{e.GetType().FullName}: {e.Message}";
        void Append(Exception e)
        {
            parts.Add(Format(e));
            if (e is AggregateException aggregate)
                foreach (var child in aggregate.InnerExceptions) Append(child);
            else if (e.InnerException is { } inner) Append(inner);
        }
        Append(error);
        var root = error.GetBaseException();
        if (parts.Count > 1) parts.Add($"根异常 {Format(root)}");
        return string.Join(" → ", parts);
    }
}
