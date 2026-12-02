using System;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Globalization;

namespace Payroll {
class Sheet {
    internal static readonly XNamespace N="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal string PathName,Kind;
    internal int Month,PayrollYear;
    internal string Employer;
    internal string Slot {get{return Kind==Ledger.Monthly?Kind+Month:Kind;}}
    internal bool Date1904;
    internal SortedDictionary<int,Dictionary<int,string>> Rows=new SortedDictionary<int,Dictionary<int,string>>();
    internal static int Col(string s) {
        int c=0; foreach(char a in s.TakeWhile(char.IsLetter)) c=c*26+char.ToUpperInvariant(a)-'A'+1;
        return c;
    }
    internal static XDocument Xml(ZipArchive z,string name) {
        var e=z.GetEntry(name);
        if(e==null) throw new InvalidDataException("엑셀 구성 요소를 찾을 수 없습니다. "+name);
        using(var f=e.Open())return XDocument.Load(f);
    }
    static string Rich(XElement el) {
        return String.Concat(el.Elements().Select(e=>e.Name==N+"t"?e.Value:
            e.Name==N+"r"?String.Concat(e.Elements(N+"t").Select(t=>t.Value)):""));
    }
    internal static Sheet Read(string path) {
        if(!String.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("xlsx 파일을 선택하세요.");
        using(var f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
        using(var z=new ZipArchive(f,ZipArchiveMode.Read)) {
            var wb=Xml(z,"xl/workbook.xml");
            XNamespace r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var rels=Xml(z,"xl/_rels/workbook.xml.rels").Root.Elements().ToDictionary(e=>(string)e.Attribute("Id"),e=>(string)e.Attribute("Target"));
            var texts=new List<string>();
            if(z.GetEntry("xl/sharedStrings.xml")!=null)texts.AddRange(Xml(z,"xl/sharedStrings.xml").Root.Elements(N+"si").Select(Rich));
            var found=new List<Sheet>();
            foreach(var tab in wb.Descendants(N+"sheet")) {
                string tar=rels[(string)tab.Attribute(r+"id")];
                string part=new Uri(new Uri("http://xlsx/xl/workbook.xml"),tar).AbsolutePath.TrimStart('/');
                var s=new Sheet{PathName=Path.GetFullPath(path)};
                var props=wb.Root.Element(N+"workbookPr");
                s.Date1904=props!=null && new[]{"1","true"}.Contains((string)props.Attribute("date1904"));
                foreach(var row in Xml(z,part).Descendants(N+"row")) {
                    int no=(int)row.Attribute("r");
                    var values=new Dictionary<int,string>();
                    foreach(var c in row.Elements(N+"c")) {
                        var type=(string)c.Attribute("t");
                        string v=(string)c.Element(N+"v")??"";
                        if(type=="s" && v!="")v=texts[int.Parse(v)];
                        if(type=="inlineStr" && c.Element(N+"is")!=null)v=Rich(c.Element(N+"is"));
                        if(type=="e" || (c.Element(N+"f")!=null && v.Length==0))v="#계산오류";
                        if(!String.IsNullOrWhiteSpace(v))values[Col((string)c.Attribute("r"))]=v.Trim();
                    }
                    if(values.Count>0)s.Rows[no]=values;
                }
                if(s.Header(1,"사원코드")>0 && s.Header(2,"지급액계")>0){
                    s.Kind=Ledger.Monthly;
                    var match=Regex.Match(Path.GetFileNameWithoutExtension(path),@"^(.*?)\s*[-_ ]\s*((?:19|20)\d{2})(0[1-9]|1[0-2])$");
                    if(!match.Success)throw new InvalidDataException("월별 급여대장 파일명은 '사업장명-YYYYMM.xlsx' 형식이어야 합니다.");
                    s.Employer=match.Groups[1].Value.Trim();s.PayrollYear=int.Parse(match.Groups[2].Value);s.Month=int.Parse(match.Groups[3].Value);
                }
                else if(s.Header(1,"소득자명")>0 && s.Header(1,"필요경비")>0 && s.Header(1,"지급금액")>0)s.Kind="기타소득";
                else if(s.Header(1,"지급월")>0 && s.Header(1,"총지급액(과세소득)")>0)s.Kind="일용직";
                else if(s.Header(1,"소득자명")>0 && s.Header(1,"지급년월일")>0)s.Kind="사업소득";
                if(s.Kind!=null)found.Add(s);
            }
            if(found.Count!=1)throw new InvalidDataException(Path.GetFileName(path)+"에서 지원하는 원천 시트 한 개를 식별할 수 없습니다. 내보낸 원래 양식을 확인하세요.");
            return found[0];
        }
    }
    internal string At(int row,int col) {
        Dictionary<int,string> data; string v;
        return Rows.TryGetValue(row,out data)&&data.TryGetValue(col,out v)?v:"";
    }
    static string Clean(string s){return Regex.Replace(Regex.Replace(s,@"\s+",""),@"^\d+[.]","");}
    internal int Header(int row,string name) {
        if(Rows.ContainsKey(row))foreach(var c in Rows[row])if(Clean(c.Value)==Clean(name))return c.Key;
        return 0;
    }
    internal int Need(int row,string name) {
        int col=Header(row,name);
        if(col==0)throw new InvalidDataException(Kind+" 파일에 '"+name+"' 열이 없습니다.");
        return col;
    }
    internal long Money(int row,int col,bool required=false) {
        string t=At(row,col);
        if(t=="" && !required)return 0;
        decimal val;
        if(!decimal.TryParse(t,NumberStyles.Number|NumberStyles.AllowParentheses,CultureInfo.InvariantCulture,out val)||val!=decimal.Truncate(val)||Math.Abs(val)>999999999999999m)
            throw Err(row,"원 단위 금액을 확인하세요 ("+Output.Column(col)+"열).");
        return (long)val;
    }
    internal Exception Err(int row,string msg){return new InvalidDataException(Kind+" "+row+"행 · "+msg);}
}
class Ledger {
    internal const string Monthly="월별 급여대장";
    internal static readonly string[] Types={Monthly,"일용직","사업소득","기타소득"};
    internal static readonly string[] Labels={"월","급여 인원","급여 지급액","신고서","급여 소득세","급여 지방세","퇴사 인원","퇴사 누적급여","퇴사 소득세","퇴사 지방세","식대(제출)","자가운전(미제출)","일용 인원","일용 지급액","일용 소득세","일용 지방세","사업 인원","사업 지급액","사업 소득세","사업 지방세","기타 인원","기타 지급액","기타 소득세","기타 지방세"};
    internal static readonly int[] ManualCols={2,5,6,7,8,9,10,21,22,23,24};
    internal static readonly string[] ExtraKeys={"D13","D20","D1","E1","F1","E2","F2","H22","H23","I23","J23","H24","H25"};
    internal static readonly string[] ExtraLabels={"상반기 신고서 급여","하반기 신고서 급여","연말 상단 금액","연말 상단 소득세 1행","연말 상단 지방세 1행","연말 상단 소득세 2행","연말 상단 지방세 2행","계속제비","연말 급여","연말 소득세","연말 지방세","인정상여 조정액","전근무 조정액"};
    internal long?[,] V=new long?[13,25];
    internal long?[,] SourceValues;
    internal Dictionary<string,long?> Extra=ExtraKeys.ToDictionary(k=>k,k=>(long?)null);
    internal List<string> Notes=new List<string>();
    internal int Year;
    internal long DayRecords,BizRecords,OtherRecords;
    internal long ContinuingMeals,ContinuingTaxablePay;
    internal bool HasDaily,HasBusiness,HasOther;
    internal long?[,] Net=new long?[13,2];
    internal long Annual(int c){return Enumerable.Range(1,12).Sum(m=>V[m,c]??0);}
    internal static Ledger Build(IEnumerable<Sheet> sources) {
        var list=sources.ToList();
        var monthly=list.Where(s=>s.Kind==Monthly).OrderBy(s=>s.Month).ToArray();
        if(monthly.Length!=12 || monthly.Select(s=>s.Month).Distinct().Count()!=12 ||
            list.Count(s=>s.Kind=="일용직")>1 || list.Count(s=>s.Kind=="사업소득")>1 || list.Count(s=>s.Kind=="기타소득")>1 || list.Any(s=>!Types.Contains(s.Kind)))
            throw new InvalidDataException("월별 급여대장 1~12월을 선택하세요. 일용직·사업소득·기타소득 자료는 유형별로 1개까지 추가할 수 있습니다.");
        if(monthly.Any(s=>s.PayrollYear!=monthly[0].PayrollYear || s.Employer!=monthly[0].Employer))
            throw new InvalidDataException("월별 급여대장의 사업장 또는 연도가 서로 다릅니다.");
        var data=new Ledger();
        data.Year=monthly[0].PayrollYear;
        data.ReadMonths(monthly);
        var daily=list.SingleOrDefault(s=>s.Kind=="일용직");
        data.HasDaily=daily!=null;
        if(daily!=null)data.Daily(daily);
        var business=list.SingleOrDefault(s=>s.Kind=="사업소득");
        data.HasBusiness=business!=null;
        if(business!=null)data.Income(business,false);
        var other=list.SingleOrDefault(s=>s.Kind=="기타소득");
        data.HasOther=other!=null;
        if(other!=null)data.Income(other,true);
        data.SourceValues=(long?[,])data.V.Clone();
        return data;
    }
    void Add(int m,int c,long v){V[m,c]=checked((V[m,c]??0)+v);}
    void ReadMonths(Sheet[] monthly){
        var cumulative=new Dictionary<string,long>();
        var employeeMeals=new Dictionary<string,long>();
        var last=new Dictionary<string,int>();
        foreach(var sheet in monthly){
            int code=sheet.Need(1,"사원코드");
            foreach(int row in sheet.Rows.Keys.Where(k=>k>2))last[sheet.At(row,code)]=sheet.Month;
        }
        bool hasYearEnd=false;
        foreach(var s in monthly){
            int m=s.Month,code=s.Need(1,"사원코드"),name=s.Need(1,"사원명"),pay=s.Need(2,"지급액계");
            int meal=s.Header(2,"식대");
            // Exports use both the short and full name for this allowance.
            int[] driving=new[]{s.Header(2,"자가운전"),s.Header(2,"자가운전보조비")}.Where(c=>c>0).Distinct().ToArray();
            int unclassified=s.Header(2,"기타비과세");
            long meals=0,vehicles=0,unassigned=0;
            int[] taxes={s.Need(2,"소득세"),s.Need(2,"지방소득세")};
            int[] annual={s.Header(2,"연말정산소득세"),s.Header(2,"연말정산지방소득세")};
            if((annual[0]==0)!=(annual[1]==0))throw s.Err(2,"연말정산 세목 열을 확인하세요.");
            hasYearEnd|=annual[0]>0;
            var ids=new HashSet<string>();
            long paid=0,count=0,candidates=0,candidatePay=0,withoutRefund=0,withoutRefundPay=0;
            long[] combined=new long[2],exit=new long[2];
            int total=0;
            foreach(int row in s.Rows.Keys.Where(k=>k>2)){
                string id=s.At(row,code);
                if(id.Replace(" ","")=="합계"){if(total!=0)throw s.Err(row,"합계 행이 중복됐습니다.");total=row;continue;}
                if(id==""||s.At(row,name)==""||!ids.Add(id))throw s.Err(row,"사원코드·성명 또는 중복 행을 확인하세요.");
                long gross=s.Money(row,pay,true);
                long vehicle=driving.Sum(c=>s.Money(row,c));
                meals+=s.Money(row,meal);vehicles+=vehicle;
                long pastMeals;employeeMeals.TryGetValue(id,out pastMeals);employeeMeals[id]=pastMeals+s.Money(row,meal);
                unassigned+=Math.Abs(s.Money(row,unclassified));
                paid+=gross;if(gross>0)count++;
                long prior;cumulative.TryGetValue(id,out prior);cumulative[id]=prior+gross-vehicle;
                long[] line={s.Money(row,taxes[0]),s.Money(row,taxes[1])};
                bool refund=line.Any(v=>v<0);
                bool lastRow=last[id]==m;
                bool inferredExit=lastRow && (m<12 || refund);
                if(m==12 && !inferredExit){ContinuingMeals+=employeeMeals[id];ContinuingTaxablePay+=cumulative[id]-employeeMeals[id];}
                if(inferredExit){
                    candidates++;candidatePay+=cumulative[id];
                    if(!refund){withoutRefund++;withoutRefundPay+=cumulative[id];}
                }
                if(refund && !lastRow)Notes.Add(m+"월 환급 후 이후 대장에도 등재된 사례가 있어 해당 세액은 일반 급여에 포함했습니다.");
                for(int t=0;t<2;t++){
                    combined[t]+=line[t];if(inferredExit && line[t]<0)exit[t]+=line[t];
                    if(annual[t]!=0){
                        long value=s.Money(row,annual[t]);string dest=(t==0?"E":"F")+(value>=0?"1":"2");
                        Extra[dest]=(Extra[dest]??0)+value;
                    }
                }
            }
            if(total==0 || s.Money(total,pay,true)!=paid || Enumerable.Range(0,2).Any(t=>s.Money(total,taxes[t],true)!=combined[t]))
                throw new InvalidDataException(m+"월 급여대장의 지급액 또는 세액이 상세행 합계와 다릅니다.");
            if(s.Money(total,meal)!=meals || driving.Sum(c=>s.Money(total,c))!=vehicles)throw s.Err(total,"비과세 수당 합계가 상세행 합계와 다릅니다.");
            V[m,11]=meals;V[m,12]=vehicles;
            if(unassigned!=0)Notes.Add(m+"월 기타비과세 금액은 식대·자가운전 분류에 포함하지 않았습니다. 별도 확인하세요.");
            V[m,3]=paid;V[m,2]=count;V[m,7]=candidates;V[m,8]=candidatePay;
            for(int t=0;t<2;t++){
                Net[m,t]=combined[t];V[m,9+t]=exit[t];V[m,5+t]=combined[t]-exit[t];
            }
            if(withoutRefund>0)Notes.Add(m+"월 퇴사 추정 "+candidates+"명 중 "+withoutRefund+"명은 환급 없이 이후 대장에서 빠진 경우입니다. 해당 누적급여 "+AppForm.Num(withoutRefundPay)+"원.");
        }
        if(hasYearEnd)foreach(string a in new[]{"E1","F1","E2","F2"})if(!Extra[a].HasValue)Extra[a]=0;
        Extra["H22"]=ContinuingMeals;
        Extra["H23"]=ContinuingTaxablePay;
    }
    void Daily(Sheet s) {
        int month=s.Need(1,"지급월"),id=s.Need(1,"주민등록번호"),person=s.Need(1,"성명"),gross=s.Need(1,"총지급액(과세소득)"),tax=s.Need(2,"소득세"),local=s.Need(2,"지방소득세"),exempt=s.Need(1,"비과세소득");
        var people=new HashSet<string>();long other=0;
        for(int m=1;m<=12;m++)for(int c=13;c<=16;c++)V[m,c]=0;
        foreach(int row in s.Rows.Keys.Where(k=>k>2)){
            int m;string raw=s.At(row,month).TrimEnd('월');
            if(!Int32.TryParse(raw,out m)||m<1||m>12)throw s.Err(row,"지급월은 1~12여야 합니다.");
            var key=PersonKey(s,row,id,person);
            if(people.Add(m+"/"+key))Add(m,13,1);
            Add(m,14,s.Money(row,gross,true));Add(m,15,s.Money(row,tax));Add(m,16,s.Money(row,local));
            other+=Math.Abs(s.Money(row,exempt));DayRecords++;
        }
        if(other!=0) Notes.Add("일용직 비과세소득이 있습니다. 일용 지급액은 원천의 과세소득만 합산했습니다.");
    }
    string PersonKey(Sheet s,int row,int id,int name){
        string a=Regex.Replace(s.At(row,id),@"[\s-]",""),b=s.At(row,name);
        if(a=="" || b=="")throw s.Err(row,"소득자 식별값 또는 성명이 누락됐습니다.");
        if(a.Contains("*")||a.Contains("●")){string message=s.Kind+"의 가린 식별번호는 성명과 함께 구분했습니다. 동명이인이면 해당 월의 인원을 확인하세요.";if(!Notes.Contains(message))Notes.Add(message);return a+"/"+b;}
        return a;
    }
    void Income(Sheet s,bool other){
        int name=s.Need(1,"소득자명"),id=s.Need(1,other?"주민(사업자)등록번호":"주민(외국인)등록번호")+1,date=s.Need(1,"지급년월일");
        int gross=s.Need(1,other?"지급금액":"지급액"),tax=s.Need(1,other?"소득/법인세":"소득세"),local=s.Need(1,"지방소득세");
        int dest=other?21:17;
        for(int m=1;m<=12;m++)for(int c=dest;c<dest+4;c++)V[m,c]=0;
        var people=new HashSet<string>();int totalRow=0;
        foreach(int row in s.Rows.Keys.Where(k=>k>1)){
            string category=s.At(row,id);
            if(s.At(row,name)=="" && new[]{"연간소득계","소액징수계","소액제외계"}.Contains(category)){
                if(category=="연간소득계")totalRow=row;continue;
            }
            DateTime day;string v=s.At(row,date);
            double serial;
            if(Regex.IsMatch(v,@"^\d{4,5}(\.\d+)?$") && double.TryParse(v,NumberStyles.Number,CultureInfo.InvariantCulture,out serial))
                day=DateTime.FromOADate(serial+(s.Date1904?1462:0));
            else if(!DateTime.TryParseExact(v,new[]{"yyyy-MM-dd","yyyy-M-d","yyyy/MM/dd","yyyy/M/d","yyyy.MM.dd","yyyyMMdd","yyyy-MM-ddTHH:mm:ss","yyyy-MM-dd HH:mm:ss"},CultureInfo.InvariantCulture,DateTimeStyles.None,out day))
                throw s.Err(row,"지급일을 확인하세요.");
            if(Year!=0 && day.Year!=Year)throw s.Err(row,"지급연도가 섞여 있습니다. 한 연도씩 내보내세요.");
            Year=day.Year; int m=day.Month;
            if(people.Add(m+"/"+PersonKey(s,row,id,name)))Add(m,dest,1);
            Add(m,dest+1,s.Money(row,gross,true));Add(m,dest+2,s.Money(row,tax));Add(m,dest+3,s.Money(row,local));
            if(other)OtherRecords++;else BizRecords++;
        }
        if(totalRow!=0 && (Annual(dest+1)!=s.Money(totalRow,gross)||Annual(dest+2)!=s.Money(totalRow,tax)||Annual(dest+3)!=s.Money(totalRow,local)))throw s.Err(totalRow,"지급 상세와 연간소득계의 금액 또는 세액이 다릅니다.");
    }
}
}
