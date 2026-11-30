using System;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Globalization;

namespace Payroll {
class Output {
    static readonly XNamespace n=Sheet.N;
    static readonly XNamespace r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal static string Column(int i){return i<=26?((char)('A'+i-1)).ToString():Column((i-1)/26)+Column((i-1)%26+1);}
    static readonly HashSet<int> missing=new HashSet<int>{2,5,6,7,9,10,11,20,21,22,23};
    XElement grid;
    Dictionary<string,long?> numbers=new Dictionary<string,long?>();
    XElement Cell(string address) {
        int col=Sheet.Col(address),row=int.Parse(new string(address.SkipWhile(char.IsLetter).ToArray()));
        var rr=grid.Elements(n+"row").FirstOrDefault(e=>(int)e.Attribute("r")==row);
        if(rr==null){rr=new XElement(n+"row",new XAttribute("r",row));var after=grid.Elements(n+"row").FirstOrDefault(e=>(int)e.Attribute("r")>row);if(after==null)grid.Add(rr);else after.AddBeforeSelf(rr);}
        var cell=rr.Elements(n+"c").FirstOrDefault(e=>(string)e.Attribute("r")==address);
        if(cell==null){cell=new XElement(n+"c",new XAttribute("r",address));var after=rr.Elements(n+"c").FirstOrDefault(e=>Sheet.Col((string)e.Attribute("r"))>col);if(after==null)rr.Add(cell);else after.AddBeforeSelf(cell);}
        return cell;
    }
    void Put(string a,long? val,string formula=null) {
        var cell=Cell(a);cell.RemoveNodes();cell.SetAttributeValue("t",formula!=null && val==null?"str":null);
        if(formula!=null)cell.Add(new XElement(n+"f",formula));
        if(val.HasValue)cell.Add(new XElement(n+"v",val.Value.ToString(CultureInfo.InvariantCulture)));
        else if(formula!=null)cell.Add(new XElement(n+"v",""));
        numbers[a]=val;
    }
    long? Get(string a){long? val;return numbers.TryGetValue(a,out val)?val:null;}
    void Sum(string dest,string args,string[] refs,int required) {
        int count=refs.Count(x=>Get(x).HasValue);
        long? val=count>=required?(long?)refs.Sum(x=>Get(x)??0):null;
        string sum="SUM("+args+")",f=required==0?sum:"IF(COUNT("+args+")="+required+","+sum+",\"\")";
        Put(dest,val,f);
    }
    void Fill(XDocument worksheet,Ledger ledger){
        grid=worksheet.Root.Element(n+"sheetData");
        for(int m=1;m<=12;m++)for(int c=2;c<=23;c++){
            if(c==4)continue;
            int row=m<=6?m+6:m+7;
            string formula=null;
            if((c==5||c==6) && ledger.Net[m,c-5].HasValue){
                string exitCell=Column(c+4)+row;
                formula="IF(ISNUMBER("+exitCell+"),"+ledger.Net[m,c-5].Value.ToString(CultureInfo.InvariantCulture)+"-"+exitCell+",\"\")";
            }
            Put(Column(c)+row,ledger.V[m,c],formula);
        }
        foreach(var kv in ledger.Extra)Put(kv.Key,kv.Value);
        foreach(string col in new[]{"E","F"})Sum(col+"3",col+"1:"+col+"2",new[]{col+"1",col+"2"},2);
        for(int c=2;c<=23;c++) {
            string a=Column(c);
            if(c!=4)foreach(int end in new[]{13,20}){
                var refs=Enumerable.Range(end-6,6).Select(i=>a+i).ToArray();
                Sum(a+end,refs[0]+":"+refs[5],refs,missing.Contains(c)?6:0);
            }
            var halves=new[]{a+"13",a+"20"};Sum(a+"21",String.Join(",",halves),halves,2);
        }
        foreach(string a in new[]{"B","C","D","E","F","G","H","I","J"}){
            var refs=Enumerable.Range(21,4).Select(i=>a+i).ToArray();
            string args=a+"21:"+a+"24";
            if(a=="H")Sum(a+"25",args,refs,4);
            else {
                string[] needed=(a=="I"||a=="J")?new[]{a+"21",a+"22"}:new[]{a+"21"};
                long? v=needed.All(x=>Get(x).HasValue)?(long?)refs.Sum(x=>Get(x)??0):null;
                Put(a+"25",v,"IF(COUNT("+String.Join(",",needed)+")="+needed.Length+",SUM("+args+"),\"\")");
            }
        }
        var columns=worksheet.Root.Element(n+"cols");
        var original=columns.Elements(n+"col").ToArray();
        columns.RemoveNodes();
        for(int c=1;c<=23;c++){
            var source=original.FirstOrDefault(e=>(int)e.Attribute("min")<=c && (int)e.Attribute("max")>=c);
            var col=source==null?new XElement(n+"col"):new XElement(source);
            double width=source==null?8.5:(double)source.Attribute("width");
            var values=numbers.Where(k=>Sheet.Col(k.Key)==c && k.Value.HasValue);
            foreach(var pair in values)width=Math.Max(width,pair.Value.Value.ToString("N0",CultureInfo.InvariantCulture).Length+4);
            col.SetAttributeValue("min",c);col.SetAttributeValue("max",c);col.SetAttributeValue("width",width);
            col.SetAttributeValue("customWidth",1);columns.Add(col);
        }
    }
    XDocument MonthlyView(XDocument half,XDocument monthly){
        // Keep the monthly tab's identity and printer relationship, and use the annual template layout.
        foreach(string name in new[]{"dimension","cols","sheetData","mergeCells"}){
            var copy=new XElement(half.Root.Element(n+name));
            var old=monthly.Root.Element(n+name);
            if(old!=null)old.ReplaceWith(copy);
            else monthly.Root.Element(n+"sheetData").AddBeforeSelf(copy);
        }
        monthly.Root.Element(n+"dimension").SetAttributeValue("ref","A1:W19");
        var view=new Output();
        view.grid=monthly.Root.Element(n+"sheetData");
        foreach(var row in view.grid.Elements(n+"row").ToList()){
            int original=(int)row.Attribute("r");
            if(original==13||original==20||original>21){row.Remove();continue;}
            int dest=original<=12?original:original==21?19:original-1;
            row.SetAttributeValue("r",dest);
            foreach(var cell in row.Elements(n+"c")){
                string col=Column(Sheet.Col((string)cell.Attribute("r")));
                cell.SetAttributeValue("r",col+dest);
            }
        }
        Action<string,string> link=(dest,source)=>{
            string refCell="'반기별'!"+source;
            view.Put(dest,Get(source),"IF(ISNUMBER("+refCell+"),"+refCell+",\"\")");
        };
        foreach(string a in new[]{"D1","E1","F1","E2","F2","E3","F3"})link(a,a);
        for(int m=1;m<=12;m++)for(int c=2;c<=23;c++){
            string a=Column(c);
            link(a+(m+6),a+(m<=6?m+6:m+7));
        }
        for(int c=2;c<=23;c++){
            string a=Column(c);
            if(c==4){link("D19","D21");continue;} // 신고서 amounts are supplied per half-year.
            var refs=Enumerable.Range(7,12).Select(i=>a+i).ToArray();
            view.Sum(a+"19",a+"7:"+a+"18",refs,missing.Contains(c)?12:0);
        }
        return monthly;
    }
    static void Replace(ZipArchive z,string name,XDocument doc){
        var old=z.GetEntry(name);if(old!=null)old.Delete();
        using(var stream=z.CreateEntry(name,CompressionLevel.Optimal).Open())doc.Save(stream,SaveOptions.DisableFormatting);
    }
    static XElement TextCell(string col,int row,string text){
        return new XElement(n+"c",new XAttribute("r",col+row),new XAttribute("t","inlineStr"),
            new XElement(n+"is",new XElement(n+"t",text)));
    }
    static void Guide(ZipArchive zip,Ledger ledger){
        var wb=Sheet.Xml(zip,"xl/workbook.xml");
        wb.Root.Element(n+"sheets").Add(new XElement(n+"sheet",new XAttribute("name","작성 안내"),new XAttribute("sheetId",90),new XAttribute(r+"id","rGuide")));
        var calc=wb.Root.Element(n+"calcPr");
        if(calc!=null){calc.SetAttributeValue("calcMode","auto");calc.SetAttributeValue("fullCalcOnLoad","1");}
        Replace(zip,"xl/workbook.xml",wb);
        var rel=Sheet.Xml(zip,"xl/_rels/workbook.xml.rels");
        rel.Root.Add(new XElement(rel.Root.Name.Namespace+"Relationship",new XAttribute("Id","rGuide"),new XAttribute("Type",r.NamespaceName+"/worksheet"),new XAttribute("Target","worksheets/guide.xml")));
        Replace(zip,"xl/_rels/workbook.xml.rels",rel);
        var ct=Sheet.Xml(zip,"[Content_Types].xml");
        ct.Root.Add(new XElement(ct.Root.Name.Namespace+"Override",new XAttribute("PartName","/xl/worksheets/guide.xml"),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        Replace(zip,"[Content_Types].xml",ct);
        var rows=new XElement(n+"sheetData");int i=0;
        Action<string,string> line=(key,val)=>{i++;rows.Add(new XElement(n+"row",new XAttribute("r",i),new XAttribute("ht",24),new XAttribute("customHeight",1),TextCell("A",i,key),TextCell("B",i,val)));};
        line("집계 기준","반기별 시트의 월별 내역과 합계는 선택한 원천 자료로 작성했습니다.");
        line("입력 내역",ledger.Year+"년 월별 급여대장 12개 · 일용직 "+ledger.DayRecords+"건 · 사업소득 "+ledger.BizRecords+"건 · 기타소득 "+(ledger.HasOther?ledger.OtherRecords+"건":"미입력"));
        line("급여 인원","지급액계가 양수인 사원코드를 월별로 셉니다. 지급액이 0원인 무급 육아휴직자는 제외하며 공제 내역은 그대로 반영합니다.");
        line("중도퇴사 추정","12월 전 마지막 등재 이후 연말까지 다시 나타나지 않은 사원을 포함합니다. 12월은 일반 세목에 음수 환급이 있는 경우만 포함합니다.");
        line("인원과 급여","퇴사 추정월에 사원의 해당 연도 누적 지급액을 집계합니다. 휴직·재입사나 12월 퇴사는 급여대장만으로 확정하기 어렵습니다.");
        line("급여 세액","퇴사 추정월에 발생한 일반 소득세·지방소득세의 음수분을 I·J열에 배분합니다. E·F열과 더하면 급여대장 월별 세목 합계와 같습니다.");
        line("연말정산","급여대장의 별도 연말정산 세액은 E1:F2에 양수·음수로 나누며 E3:F3에 합산합니다.");
        line("일용직·사업소득","지급월별로 소득자를 한 번씩 셉니다. 일용직은 과세 지급액, 사업소득은 원천의 지급액을 사용합니다.");
        line("기타소득","T열 인원은 같은 달 중복을 제거합니다. U열은 필요경비 차감 전 지급금액, V·W열은 소득/법인세와 지방소득세입니다.");
        line("자료 범위","신고서 급여(D), 비과세 분류(K), 연말·인정상여·전근무 조정 등 원천에서 구분되지 않는 항목은 비워 두었습니다.");
        line("연인원","반기·연간 인원은 월별 인원의 합입니다. 같은 소득자가 여러 달에 걸쳐 지급받으면 각 지급월에 포함됩니다.");
        foreach(var note in ledger.Notes)line("확인 사항",note);
        foreach(int c in Ledger.ManualCols)for(int m=1;m<=12;m++)if(ledger.V[m,c]!=ledger.SourceValues[m,c]){
            line("사용자 보완",m+"월 "+Ledger.Labels[c-1]+"  ·  원천 집계 "+(ledger.SourceValues[m,c].HasValue?AppForm.Num(ledger.SourceValues[m,c]):"빈칸")+"  →  확인값 "+(ledger.V[m,c].HasValue?AppForm.Num(ledger.V[m,c]):"빈칸"));
        }
        var guide=new XDocument(new XElement(n+"worksheet",new XElement(n+"cols",
            new XElement(n+"col",new XAttribute("min",1),new XAttribute("max",1),new XAttribute("width",23),new XAttribute("customWidth",1)),
            new XElement(n+"col",new XAttribute("min",2),new XAttribute("max",2),new XAttribute("width",125),new XAttribute("customWidth",1))),rows));
        Replace(zip,"xl/worksheets/guide.xml",guide);
    }
    internal static void Save(string path,Ledger ledger,IEnumerable<Sheet> sources,bool overwrite) {
        path=Path.GetFullPath(path);
        if(!String.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("결과 파일 확장자는 .xlsx여야 합니다.");
        if(sources.Any(s=>String.Equals(s.PathName,path,StringComparison.OrdinalIgnoreCase)))throw new IOException("원천 파일과 다른 이름으로 저장하세요.");
        if(!overwrite && File.Exists(path))throw new IOException("같은 이름의 결과 파일이 있습니다.");
        string tmp=Path.Combine(Path.GetDirectoryName(path),Guid.NewGuid().ToString("N")+".tmp");
        try{
            using(var dst=new FileStream(tmp,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None)){
                using(var src=Assembly.GetExecutingAssembly().GetManifestResourceStream("Template.xlsx"))src.CopyTo(dst);
                dst.Position=0;
                using(var zip=new ZipArchive(dst,ZipArchiveMode.Update,true)){
                    var xml=Sheet.Xml(zip,"xl/worksheets/sheet1.xml");var output=new Output();output.Fill(xml,ledger);
                    var monthly=output.MonthlyView(xml,Sheet.Xml(zip,"xl/worksheets/sheet2.xml"));
                    Replace(zip,"xl/worksheets/sheet2.xml",monthly);
                    Replace(zip,"xl/worksheets/sheet1.xml",xml);Guide(zip,ledger);
                }
            }
            if(overwrite && File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
        } finally{if(File.Exists(tmp))File.Delete(tmp);}
    }
}
}
