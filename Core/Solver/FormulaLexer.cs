namespace ExcelTurboRunner.Core.Solver;

// Offsets are UTF-16 indices. Each recognized span consumes its delimiters. No
// regex search, including on malformed strings or on the contents of quotes.
internal static class FormulaLexer
{
    internal enum Kind { End, StringLiteral, Reference, Name, Function, Number, Error, Symbol, Opaque, Invalid }
    internal readonly record struct Token(Kind Type, int Start, int End, int Body, string? Sheet = null)
    {
        public string Text(string text) => text[Start..End];
        public string Value(string text) => text[Body..End];
    }
    internal static IEnumerable<Token> Scan(string text)
    {
        int p=0;
        while (Next(text,ref p) is { Type:not Kind.End } t) yield return t;
    }
    private static bool Word(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '$';
    private static int Spaces(string s,int i)
    {
        while(i<s.Length && char.IsWhiteSpace(s[i])) i++;
        return i;
    }
    private static bool Quote(string s,ref int i,char q)
    {
        i++;
        while(i<s.Length)
        {
            if(s[i++]!=q) continue;
            if(i==s.Length || s[i]!=q) return true;
            i++;
        }
        return false;
    }
    // 1 = column, 2 = row, 3 = cell. Reject overflow before parsing digits.
    private static int Axis(ReadOnlySpan<char> s)
    {
        if(s.Length is 0 or >12) return 0;
        int i=s[0]=='$'?1:0, col=0, row=0;
        while(i<s.Length && char.IsAsciiLetter(s[i]))
        {
            col=col*26+char.ToUpperInvariant(s[i++])-'A'+1;
            if(col>16384)return 0;
        }
        if(i==s.Length)return col==0?0:1;
        if(col!=0 && s[i]=='$') i++;
        if(i==s.Length || s[i]=='0')return 0;
        for(;i<s.Length;i++)
        {
            if(!char.IsAsciiDigit(s[i]))return 0;
            row=row*10+s[i]-'0';
            if(row>1048576)return 0;
        }
        return col==0?2:3;
    }

    internal static Token Next(string s,ref int i)
    {
        int start=i=Spaces(s,i), n=s.Length;
        if(i==n)return new(Kind.End,i,i,i);
        char c=s[i];
        if(c=='"')
        {
            bool ok=Quote(s,ref i,c);
            return new(ok?Kind.StringLiteral:Kind.Invalid,start,i,start);
        }
        if(c=='[')
        {
            int depth=0;
            do { char a=s[i++]; if(a=='[')depth++;else if(a==']')depth--; }while(i<n && depth>0);
            // Do not reinterpret the suffix of [book]sheet!A1 as a local link.
            while(i<n && (Word(s[i])||s[i] is '!' or ':'))i++;
            return new(depth==0?Kind.Opaque:Kind.Invalid,start,i,start);
        }
        if(c=='#')
        {
            i++;
            while(i<n && (char.IsAsciiLetterOrDigit(s[i]) || s[i] is '/' or '?' or '_' or '!'))i++;
            return new(Kind.Error,start,i,start);
        }
        string? sheet=null;
        if(c=='\'')
        {
            if(!Quote(s,ref i,c) || i>=n || s[i]!='!')
                return new(Kind.Invalid,start,i,start);
            sheet=s[(start+1)..(i-1)].Replace("''","'");
            i++;
        }
        else if(Word(c))
        {
            while(i<n && Word(s[i]))i++;
            if(i<n && s[i]=='!') { sheet=s[start..i]; i++; }
        }
        else
        {
            i++;
            if(i<n && (c is '<' or '>' && s[i]=='=' || c=='<' && s[i]=='>'))i++;
            return new(Kind.Symbol,start,i,start);
        }
        int body=sheet==null?start:i;
        if(sheet!=null)
        {
            while(i<n && Word(s[i])) i++;
            if(i==body || sheet.Length==0)return new(Kind.Invalid,start,i,body);
            if(sheet.Contains('[')||sheet.Contains(':'))return new(Kind.Opaque,start,i,body);
        }
        int after=Spaces(s,i);
        if(after<n && s[after]=='(' && !char.IsAsciiDigit(s[body]))
            return new(Kind.Function,start,i,body,sheet);
        int axis=Axis(s.AsSpan(body,i-body));
        if(axis!=0 && after<n && s[after]==':')
        {
            int other=Spaces(s,after+1), end=other;
            // Bounded lookahead also prevents consuming the next sheet name in 3-D refs.
            while(end<n && end-other<=12 && Word(s[end]))end++;
            if((end==n || s[end]!='!') && Axis(s.AsSpan(other,end-other))==axis)
            {
                i=end;
                return new(Kind.Reference,start,i,body,sheet);
            }
        }
        if(axis==3)return new(Kind.Reference,start,i,body,sheet);
        if(sheet==null && (char.IsAsciiDigit(c)||c=='.'))
        {
            if(i+1<n && s[i] is '+' or '-' && s[i-1] is 'e' or 'E' && char.IsAsciiDigit(s[i+1]))
            {
                i++;
                while(i<n && char.IsAsciiDigit(s[i]))i++;
            }
            return new(Kind.Number,start,i,body);
        }
        return new(Kind.Name,start,i,body,sheet);
    }
}
