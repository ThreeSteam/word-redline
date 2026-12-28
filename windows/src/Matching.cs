using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

static class MatchFiles
{
    static readonly string[] kinds = {
        "补充协议|补充合同",
        "章程修正案|章程修订案",
        "股东会决议|股东大会决议|股东决定|股东决议|shareholders?resolution",
        "董事会决议|董事决定|boardresolution",
        "股东协议|股東協議|股东协定|shareholders?agreement",
        "公司章程|章程|articlesofassociation|constitution",
        "股权转让|股份转让|股权购买|sharepurchase|equitytransfer",
        "投资协议|增资协议|增资扩股协议|增资认购|股份认购|投资合同|investmentagreement|subscriptionagreement",
        "保密协议|保密合同|nondisclosureagreement|confidentialityagreement",
        "合伙协议|partnershipagreement",
        "意向书|投资条款清单|termsheet",
        "认购协议|认购合同",
        "回购协议|回购合同",
        "借款协议|借款合同|loanagreement",
        "股权质押|股份质押",
        "保证合同|保证协议",
        "交割确认|交割证明",
        "股东名册|股东名单",
        "出资证明",
        "授权委托书|授权书|powerofattorney",
    };
    static readonly string[] aliases = "sha|aoa|spa|ssa|nda|lpa|loi|poa".Split('|');
    static readonly int[] types = {4,5,6,7,8,9,10,19};
    sealed class Name {
        public string path, text, key;
        public int kind=-1;
        public HashSet<string> grams=new HashSet<string>();
        public Name(string file) {
            path=file;
            string raw=Path.GetFileNameWithoutExtension(file).Normalize(System.Text.NormalizationForm.FormKC).ToLowerInvariant();
            raw=Regex.Replace(raw,@"(?<![a-z])v(?:er)?[ ._-]?\d+(?:\.\d+)*|20\d{2}[-_.年]?\d{1,2}[-_.月]?\d{1,2}日?|(?<!\d)\d{4,8}(?!\d)|^\s*\d{1,3}[、._ -]+|清洁版|修订版|定稿|初稿|草稿|终稿|最终版|签署版|修改版|最新版|新版|旧版|反馈版|对比版|无修订版|(?<![a-z])(?:clean|final|draft|revised|redline|markup)(?![a-z])","");
            text=Regex.Replace(raw,@"[^\p{L}\d]","");
            key=text;
            for(int i=0;i<kinds.Length;i++){
                if(!Regex.IsMatch(text,kinds[i]))continue;
                kind=i;
                key=Regex.Replace(text,kinds[i],"");
                break;
            }
            var alias=Regex.Match(raw,"(?<![a-z])(sha|aoa|spa|ssa|nda|lpa|loi|poa)(?![a-z])");
            if(alias.Success){
                int type=types[Array.IndexOf(aliases,alias.Value)];
                if(kind<0)kind=type;
                if(type==kind)key=key.Replace(alias.Value,"");
            }
            key=Regex.Replace(key,"有限责任公司|股份有限公司|有限公司|公司|项目|协议书|协议|合同|律师|反馈|修订|修改|版本|agreement|limited","");
            for(int j=1;j<key.Length;j++)grams.Add(key.Substring(j-1,2));
        }
    }
    static double Score(Name a,Name b) {
        if(string.Equals(a.path,b.path,StringComparison.OrdinalIgnoreCase))return -1;
        if(a.kind!=b.kind)return -1;
        if(a.text.Length>0 && a.text==b.text)return 1;
        if(a.key.Length>0 && a.key==b.key)return .98;
        int common=a.grams.Count(b.grams.Contains);
        int shorter=Math.Min(a.grams.Count,b.grams.Count);
        double overlap=shorter==0?0:.6*common/shorter+.8*common/(a.grams.Count+b.grams.Count);
        if(a.kind>=0)return .60+.36*overlap;
        return common<2?0:overlap;
    }
    public static int[] Suggest(IList<string> old,IList<string> newer) {
        if(old.Count==1)return newer.Select(p=>string.Equals(p,old[0],StringComparison.OrdinalIgnoreCase)?-1:0).ToArray();
        var names=old.Select(p=>new Name(p)).ToArray();
        return newer.Select(path=>{
            var b=new Name(path);
            double best=-1,second=-1;
            int index=-1;
            for(int i=0;i<names.Length;i++){
                double score=Score(names[i],b);
                if(score>best){second=best;best=score;index=i;}
                else if(score>second)second=score;
            }
            return best>=.58 && best-second>=.10?index:-1;
        }).ToArray();
    }
}

