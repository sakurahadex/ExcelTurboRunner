namespace ExcelTurboRunner.Core.Columnar;

internal sealed partial class VectorizedExecutor
{
    private readonly record struct InputPart(CellTag Tag,long Payload);
    // The representative row is the dictionary key. Compare full typed tuples
    // on collisions without allocating or copying a six-value struct on each probe.
    private sealed class RowComparer(ColumnData[] inputs):IEqualityComparer<int>
    {
        private static InputPart Part(ColumnData data,int i)
        {
            if(i>=data.UsedRowCount)return default;
            var tag=(CellTag)data.Tags[i];
            return new(tag,tag switch
            {
                CellTag.Number or CellTag.Bool=>BitConverter.DoubleToInt64Bits(data.Numbers[i]),
                CellTag.String or CellTag.Error=>data.StringOrErrorIds[i],
                _=>0
            });
        }
        public bool Equals(int x,int y)
        {
            foreach(var input in inputs)if(Part(input,x)!=Part(input,y))return false;
            return true;
        }
        public int GetHashCode(int row)
        {
            var hash=new HashCode();
            foreach(var input in inputs)
            {
                var v=Part(input,row);
                hash.Add((byte)v.Tag);hash.Add(v.Payload);
            }
            return hash.ToHashCode();
        }
    }
    internal readonly HashSet<int> Compressed=[];
    internal long DictionarySaved;
    private readonly Dictionary<int,int[]> _scatter=[];

    private int[]? DictionaryExecutionOptimizer(int id)
    {
        var b=_store.Blocks[id];
        if(b.Length<4096||_excluded.Contains(id)||b.Unsupported||b.Template.Fallback||b.IsDynamicBlock)return null;
        static bool Pure(Expr e)=>e.Op is not ("ROW" or "COLUMN" or "UNSUPPORTED" or "INDIRECT" or "OFFSET" or "RAND" or "TODAY" or "NOW" or "RANDBETWEEN")
            && e.Args.All(Pure);
        if(!Pure(_roots[id]))return null;
        var varying=new List<ColumnData>();
        foreach(var a in b.Template.References)
        {
            var start=Reference(a,b.SheetId,b.ColIndex,b.StartRow);
            var end=Reference(a,b.SheetId,b.ColIndex,b.EndRow);
            if(!start.Range||!end.Range)return null;
            var region=start.Area;
            if(region.Sheet==b.SheetId && region.Left<=b.ColIndex && region.Right>=b.ColIndex)return null;
            // Entire invariant lookup ranges contribute no row-dependent operands.
            if(a.First.Row is not {Absolute:false} && a.Last.Row is not {Absolute:false})continue;
            if(region.Width!=1||region.Height!=1||region.Top!=b.StartRow||end.Area.Height!=1||end.Area.Top!=b.EndRow)return null;
            if(_store.Columns.TryGetValue(new(region.Sheet,region.Left),out var col)&&!varying.Contains(col))varying.Add(col);

        }
        if(varying.Count==0)return null;
        foreach(var data in varying)
        {
            int length=Math.Min(b.EndRow,data.UsedRowCount)-b.StartRow+1;
            if(length>0 && data.Tags.AsSpan(b.StartRow-1,length).IndexOfAny((byte)CellTag.Pending,(byte)CellTag.Visiting)>=0)return null;
        }
        var seen=new HashSet<int>(new RowComparer(varying.ToArray()));
        for(int j=0;j<256;j++)
        {
            seen.Add(b.StartRow-1+(int)((long)j*(b.Length-1)/255));
            if(seen.Count*5>=256)return null;
        }
        seen.Clear();
        var rowMap=new int[b.Length];
        for(int j=0;j<b.Length;j++)
        {
            if((j&255)==0)token.ThrowIfCancellationRequested();
            int row=b.StartRow+j;
            if(seen.TryGetValue(row-1,out int prior))rowMap[j]=prior+1;
            else
            {
                seen.Add(row-1);
                if(seen.Count*5>=b.Length)return null;
            }
        }
        return rowMap;
    }
}
