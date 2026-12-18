using System.Globalization;
using System.Text;

namespace ExcelTurboRunner.Core.Columnar;

internal readonly record struct Region(int Sheet,int Left,int Top,int Right,int Bottom)
{
    public int Width => Right-Left+1;
    public int Height => Bottom-Top+1;
    public bool Valid => Left>0 && Top>0 && Right>=Left && Bottom>=Top && Right<=FormulaLexer.MaxColumn && Bottom<=FormulaLexer.MaxRow;
}

internal readonly record struct Scalar(CellTag Tag,double Number=0,string? Text=null,Region Area=default)
{
    public bool Failed => Tag==CellTag.Error;
    public bool Range => Tag==CellTag.Reference;
    public static Scalar Num(double n)=>double.IsFinite(n)?new(CellTag.Number,n):Error("#NUM!");
    public static Scalar Bool(bool b)=>new(CellTag.Bool,b?1:0);
    public static Scalar Str(string s)=>new(CellTag.String,Text:s);
    public static Scalar Error(string s)=>new(CellTag.Error,Text:s);
    public static Scalar Ref(Region r)=>r.Valid ? new(CellTag.Reference,Area:r) : Error("#REF!");
    public string Display()=>Tag switch
    {
        CellTag.Number=>Number.ToString("G15",CultureInfo.InvariantCulture),
        CellTag.Bool=>Number==0?"FALSE":"TRUE",
        _=>Text??""
    };
}

// Only templates own nodes. Relative operands stay relative across both axes of a shared range.
internal sealed class Expr(string op,params Expr[] children)
{
    public CseBlock? Shared { get; init; }
    public readonly string Op=op;
    public readonly Expr[] Args=children;
    public Scalar Literal { get; init; }
    public Area Address { get; init; }
}

internal sealed class TemplateCompiler
{
    private readonly Dictionary<string,Expr> _cache=new(StringComparer.Ordinal);
    public int Count=>_cache.Count;
    public Expr Compile(FormulaTemplate template)
    {
        if(_cache.TryGetValue(template.Signature,out var expr))return expr;
        try { expr=new Parser(template).Parse(); }
        catch(FormatException) { expr=new("UNSUPPORTED"); }
        _cache.Add(template.Signature,expr);
        return expr;
    }

    private sealed class Parser(FormulaTemplate template)
    {
        private readonly string _s=template.Original;
        private int _p,_ref,_depth,_ops;
        private char Peek=>_p<_s.Length?_s[_p]:'\0';
        private void Skip(){while(char.IsWhiteSpace(Peek))_p++;}
        private bool Eat(char c){Skip();if(Peek!=c)return false;_p++;return true;}
        private static Expr Const(Scalar value)=>new("literal"){Literal=value};
        public Expr Parse()
        {
            Eat('=');
            var root=Read();
            Skip();
            if(_p!=_s.Length)throw new FormatException();
            return root;
        }

        private Expr Read(int minimum=1)
        {
            if(++_depth>100)throw new FormatException();
            Skip();
            var left=Atom();
            while(true)
            {
                Skip();
                int priority=Peek switch {'=' or '<' or '>'=>1,'&'=>2,'+' or '-'=>3,'*' or '/'=>4,'^'=>5,'%'=>6,_=>0};
                if(priority<minimum)break;
                if(++_ops>256)throw new FormatException();
                int start=_p++;
                if(_s[start]=='<' && Peek is '=' or '>' || _s[start]=='>' && Peek=='=')_p++;
                left=priority==6?new("%",left):new(_s[start.._p],left,Read(priority+1));
            }
            _depth--;
            return left;
        }

        private Expr Atom()
        {
            if(_ref<template.References.Length && template.References[_ref].Start==_p)
            {
                var a=template.References[_ref++];
                _p=a.End;
                return new("ref"){Address=a};
            }
            if(Eat('(')){var e=Read();if(!Eat(')'))throw new FormatException();return e;}
            if(Eat('-'))return new("neg",Read(7));
            if(Eat('+'))return Read(7);
            if(Eat('"'))
            {
                var t=new StringBuilder();
                while(_p<_s.Length)
                {
                    char ch=_s[_p++];
                    if(ch=='"'){if(Peek!='"')return Const(Scalar.Str(t.ToString()));_p++;}
                    t.Append(ch);
                }
                throw new FormatException();
            }
            int start=_p;
            if(char.IsAsciiDigit(Peek)||Peek=='.')
            {
                while(char.IsAsciiDigit(Peek)||Peek=='.')_p++;
                if(Peek is 'e' or 'E')
                {
                    _p++;
                    if(Peek is '+' or '-')_p++;
                    while(char.IsAsciiDigit(Peek))_p++;
                }
                return Const(Scalar.Num(double.Parse(_s.AsSpan(start,_p-start),NumberStyles.Float,CultureInfo.InvariantCulture)));
            }
            if(Peek=='#')
            {
                foreach(string code in new[]{"#DIV/0!","#VALUE!","#NUM!","#REF!","#N/A","#NAME?","#NULL!"})
                    if(_s.AsSpan(_p).StartsWith(code,StringComparison.OrdinalIgnoreCase))
                    { _p+=code.Length; return Const(Scalar.Error(code)); }
            }
            while(char.IsLetterOrDigit(Peek)||Peek is '_' or '.')_p++;
            if(start==_p)throw new FormatException();
            string name=_s[start.._p].ToUpperInvariant();
            if(name.StartsWith("_XLFN.",StringComparison.Ordinal))name=name[6..];
            if(!Eat('('))return name is "TRUE" or "FALSE"?Const(Scalar.Bool(name=="TRUE")):throw new FormatException();
            List<Expr> args=[];
            if(!Eat(')'))
            {
                do { Skip();args.Add(Peek is ',' or ')' or ';'? Const(default):Read()); }
                while(Eat(',')||Eat(';'));
                if(!Eat(')'))throw new FormatException();
            }
            return new(name,args.ToArray());
        }
    }
}
