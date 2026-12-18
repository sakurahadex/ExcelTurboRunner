using System.Text.RegularExpressions;
using ExcelTurboRunner.Core.FormulaTurbo;
using ExcelTurboRunner.Core.Parser;
using ExcelTurboRunner.Core.Solver;

namespace ExcelTurboRunner.Core.Engine;

// Only counts leave the background scan. No references to the full cell graph survive in the UI.
internal sealed partial record WorkbookWorkload(double UncompressedXmlMB, int TotalFormulaCount,
    bool HasCircularIteration, int RangeAndLookupFormulaCount, int VolatileOrHeavyFuncCount,
    int ThinCandidates = 0)
{
    internal double EstExcelMB => 150 + UncompressedXmlMB * 5;
    internal int MemCap(long availablePhysicalMB) => (int)Math.Clamp(Math.Floor(availablePhysicalMB * 0.65 / EstExcelMB),0,int.MaxValue);

    private static (bool Range,bool Heavy) Features(string text,IEnumerable<FormulaLexer.Token> tokens)
    {
        bool range=false,heavy=false;
        foreach(var t in tokens)
        {
            if (t.Type==FormulaLexer.Kind.Reference && text.AsSpan(t.Body,t.End-t.Body).Contains(':'))range=true;
            if(t.Type!=FormulaLexer.Kind.Function)continue;
            string name=t.Value(text).ToUpperInvariant();
            switch(name[(name.LastIndexOf('.')+1)..])
            {
                case "SUMPRODUCT":case "VLOOKUP":case "HLOOKUP":case "XLOOKUP":case "INDEX":case "MATCH":range=true;break;
                case "OFFSET":case "INDIRECT":case "IRR":case "XIRR":case "MIRR":case "RAND":case "RANDBETWEEN":
                case "NOW":case "TODAY":case "CELL":case "INFO":heavy=true;break;
            }
        }
        return (range,heavy);
    }

    internal static WorkbookWorkload Count(FormulaBook book, double size, CancellationToken token)
    {
        int ranges = 0, heavy = 0, seen = 0;
        var cached=book.Templates.ToDictionary(p=>p.Key,p=>Features(p.Value.Text,p.Value.Tokens));
        foreach (var (cell, value) in book.Formulas)
        {
            if ((seen++ & 4095) == 0) token.ThrowIfCancellationRequested();
            var f=book.Shared.TryGetValue(cell,out var key) && cached.TryGetValue(key,out var shared)
                ? shared : Features(value,FormulaLexer.Scan(value));
            if(f.Range)ranges++;
            if(f.Heavy)heavy++;
        }
        return new(size,book.Formulas.Count,book.Iterate,ranges,heavy);
    }
}

internal readonly record struct MacroWorkload(bool CanShard, long? Steps, int Muted = 0, int Deferred = 0)
{
    internal string? Blocker {get;init;}
    internal int OutputLine {get;init;}
    internal bool RequiresEventsOff => OutputLine>0;
    internal static MacroWorkload Inspect(VbaProject project, VbaSub sub)
    {
        try
        {
            var target = new MacroTarget(sub.ModuleName,sub.Name);
            var plan = BlindShardExecutor.PlanForRun(project,target,2,_=>{},out var steps);
            return new(plan.Workers>1,steps)
            {Blocker=plan.Reason??(steps==1?$"第 {sub.StartLine} 行过程只有 1 个计算步":null),OutputLine=plan.OutputLine};
        }
        catch (Exception e) when (e is InvalidOperationException or NotSupportedException or RegexMatchTimeoutException)
        {
            return new(false,null){Blocker=e.Message};
        }
    }

    internal MacroWorkload WithTiers(FormulaBook book,VbaProject project,VbaSub sub,string[] candidates)
    {
        if (!CanShard || book.Graph.DynamicCells.Count != 0) return this;
        try
        {
            var target = new MacroTarget(sub.ModuleName,sub.Name);
            var access = MacroSheetAccess.Analyze(project,target,book,book.ActiveSheet);
            var tiers = RequiredSheets.SplitBySheet(book.Graph,access,candidates);
            if (tiers.SkipReason != null) return this;
            return this with { Muted = tiers.Tier0.Values.Sum(),
                Deferred = tiers.Tier2.Sum(sheet => book.Graph.InputsBySheet[sheet].FormulaCount) };
        }
        catch (RegexMatchTimeoutException) { return this; }
    }
}
