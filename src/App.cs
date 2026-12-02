using System;
using System.IO;
using System.Drawing;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Windows.Forms;

namespace Payroll {
class AppForm:Form {
    Dictionary<string,Sheet> files=new Dictionary<string,Sheet>();
    Ledger ledger;
    readonly Label[] names=new Label[Ledger.Types.Length];
    readonly Label status=new Label();
    readonly Button export=new Button(),edit=new Button();
    readonly DataGridView preview=Grid();
    readonly TabControl tabs=new TabControl();
    static readonly int[] PreviewCols={2,3,5,6,7,8,9,10,11,12,13,14,17,18,21,22};
    static readonly Color Ink=Color.FromArgb(27,48,55),Teal=Color.FromArgb(20,99,93);
    bool amended;
    internal static DataGridView Grid(){
        var g=new DataGridView{Dock=DockStyle.Fill,BackgroundColor=Color.White,BorderStyle=BorderStyle.None,RowHeadersVisible=false,AllowUserToAddRows=false,AllowUserToDeleteRows=false,AllowUserToResizeRows=false,AutoGenerateColumns=false,EnableHeadersVisualStyles=false,ColumnHeadersHeight=38,GridColor=Color.FromArgb(222,230,232),ClipboardCopyMode=DataGridViewClipboardCopyMode.EnableWithoutHeaderText};
        g.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(228,239,238);
        g.ColumnHeadersDefaultCellStyle.ForeColor=Color.FromArgb(28,69,67);
        g.DefaultCellStyle.SelectionBackColor=Color.FromArgb(208,233,230);
        g.DefaultCellStyle.SelectionForeColor=Color.Black;
        g.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(247,250,250);
        g.RowTemplate.Height=30;
        return g;
    }
    internal static void StyleButton(Button b,string text,bool primary=false){
        b.Text=text;b.AutoSize=true;b.MinimumSize=new Size(88,36);b.FlatStyle=FlatStyle.Flat;b.Padding=new Padding(7,0,7,0);
        b.BackColor=primary?Teal:Color.White;b.ForeColor=primary?Color.White:Ink;
        b.FlatAppearance.BorderColor=primary?Teal:Color.FromArgb(182,200,203);b.Cursor=Cursors.Hand;
    }
    internal static void Column(DataGridView g,string id,string label,int width,bool locked){
        var c=new DataGridViewTextBoxColumn{Name=id,HeaderText=label,Width=width,ReadOnly=locked,SortMode=DataGridViewColumnSortMode.NotSortable};
        c.DefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleRight;c.DefaultCellStyle.Padding=new Padding(0,0,5,0);
        g.Columns.Add(c);
    }
    public AppForm(string[] initialFiles){
        Text="급여·소득 집계";Font=new Font("맑은 고딕",10);ForeColor=Ink;BackColor=Color.FromArgb(246,249,248);
        StartPosition=FormStartPosition.CenterScreen;ClientSize=new Size(925,675);MinimumSize=new Size(780,620);AutoScaleMode=AutoScaleMode.Dpi;
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(24,18,24,16),RowCount=4,ColumnCount=1};
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
        foreach(int h in new[]{61,35})layout.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,62));
        Controls.Add(layout);
        var heading=new Label{Text="급여·소득 집계",Font=new Font(Font.FontFamily,24,FontStyle.Bold),Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};
        layout.Controls.Add(heading,0,0);
        status.Text="같은 사업장·연도의 급여대장 12개와 일용직·사업소득·기타소득 자료를 선택하세요.";status.Dock=DockStyle.Fill;layout.Controls.Add(status,0,1);
        tabs.Dock=DockStyle.Fill;tabs.Padding=new Point(16,6);layout.Controls.Add(tabs,0,2);
        var input=new TabPage("원천 파일"){BackColor=Color.White,Padding=new Padding(22,15,22,12)};
        var summary=new TabPage("월별 집계"){BackColor=Color.White,Padding=new Padding(8)};
        tabs.TabPages.Add(input);tabs.TabPages.Add(summary);
        var items=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=3,RowCount=7};
        items.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,136));items.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));items.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,100));
        foreach(int h in new[]{50,48,48,48,48,44})items.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
        items.RowStyles.Add(new RowStyle(SizeType.Percent,100));input.Controls.Add(items);
        var choose=new Button{Anchor=AnchorStyles.Left};StyleButton(choose,"엑셀 파일 선택",true);choose.Click+=(a,b)=>Pick(null);
        items.Controls.Add(choose,0,0);items.SetColumnSpan(choose,3);
        for(int j=0;j<Ledger.Types.Length;j++){
            string type=Ledger.Types[j];
            items.Controls.Add(new Label{Text=type,Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,Font=new Font(Font,FontStyle.Bold)},0,j+1);
            names[j]=new Label{Text="선택 전",ForeColor=Color.DimGray,Dock=DockStyle.Fill,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft};
            items.Controls.Add(names[j],1,j+1);
            var one=new Button{Anchor=AnchorStyles.Right};StyleButton(one,"선택");one.Click+=(a,b)=>Pick(type);items.Controls.Add(one,2,j+1);
        }
        var hint=new Label{Text="급여대장 12개로 집계할 수 있습니다. 일용직·사업소득·기타소득은 자료가 있을 때 추가하세요.",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};
        items.Controls.Add(hint,0,5);items.SetColumnSpan(hint,3);
        var sourcesText=new Label{Text="급여대장의 월은 파일명 끝의 연월(사업장명-YYYYMM.xlsx)로 구분합니다. 다른 소득 자료는 유형별로 한 개씩 추가할 수 있습니다.",Dock=DockStyle.Fill,ForeColor=Color.DimGray};
        items.Controls.Add(sourcesText,0,6);items.SetColumnSpan(sourcesText,3);
        var summaryLayout=new TableLayoutPanel{Dock=DockStyle.Fill,RowCount=2,ColumnCount=1};
        summaryLayout.RowStyles.Add(new RowStyle(SizeType.Percent,100));summaryLayout.RowStyles.Add(new RowStyle(SizeType.Absolute,38));
        summary.Controls.Add(summaryLayout);summaryLayout.Controls.Add(preview,0,0);
        summaryLayout.Controls.Add(new Label{Text="급여 인원은 지급액이 있는 사원만 셉니다. 미확인 항목은 ‘인원·세액 보완’에서 확인하세요.",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft},0,1);
        preview.ReadOnly=true;preview.RowTemplate.Height=26;
        Column(preview,"m","월",46,true);
        foreach(int c in PreviewCols)Column(preview,"c"+c,Ledger.Labels[c-1],c==3||c==8||c==14||c==18?122:97,true);
        preview.Columns[0].Frozen=true;
        foreach(DataGridViewColumn c in preview.Columns)if(!c.Frozen){c.FillWeight=c.Width;c.MinimumWidth=(int)(c.Width*0.76);c.AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;}
        var bar=new FlowLayoutPanel{FlowDirection=FlowDirection.RightToLeft,Dock=DockStyle.Fill,Padding=new Padding(0,12,0,0)};
        StyleButton(export,"결과 엑셀 저장",true);StyleButton(edit,"인원·세액 보완");export.Enabled=edit.Enabled=false;
        bar.Controls.Add(export);bar.Controls.Add(edit);layout.Controls.Add(bar,0,3);
        edit.Click+=(a,b)=>Edit();export.Click+=(a,b)=>SaveFile();
        AllowDrop=true;
        DragEnter+=(a,b)=>b.Effect=b.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;
        DragDrop+=(a,b)=>{var paths=b.Data.GetData(DataFormats.FileDrop) as string[];if(paths!=null)Import(paths,null);};
        if(initialFiles.Length>0)Shown+=(a,b)=>Import(initialFiles,null);
    }
    void Pick(string expected){
        using(var f=new OpenFileDialog{Title=expected==null?"원천 엑셀 선택":expected+" 엑셀 선택",Filter="Excel 통합 문서 (*.xlsx)|*.xlsx",Multiselect=expected==null||expected==Ledger.Monthly}){
            if(f.ShowDialog(this)==DialogResult.OK)Import(f.FileNames,expected);
        }
    }
    void Import(string[] paths,string expected){
        try{
            var list=paths.Select(Sheet.Read).ToList();
            if(expected!=null && list.Any(s=>s.Kind!=expected))throw new InvalidDataException(expected+" 원천 파일을 선택하세요.");
            if(list.Select(s=>s.Slot).Distinct().Count()!=list.Count)throw new InvalidDataException("같은 월의 급여대장 또는 같은 유형의 집계 파일을 중복 선택했습니다.");
            bool fullBatch=list.Count(s=>s.Kind==Ledger.Monthly)==12;
            var next=fullBatch && files.Values.Any(s=>s.Kind==Ledger.Monthly)?new Dictionary<string,Sheet>():new Dictionary<string,Sheet>(files);
            foreach(var s in list)next[s.Slot]=s;
            bool ready=next.Values.Count(s=>s.Kind==Ledger.Monthly)==12;
            Ledger result=ready?Ledger.Build(next.Values):null;
            if(amended && MessageBox.Show(this,"원천 자료를 교체하면 입력한 보완값이 초기화됩니다. 계속할까요?",Text,MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
            files=next;ledger=result;amended=false;
            for(int i=0;i<Ledger.Types.Length;i++){
                string type=Ledger.Types[i];var group=files.Values.Where(s=>s.Kind==type).OrderBy(s=>s.Month).ToArray();
                if(group.Length==0){names[i].Text="선택 전";continue;}
                names[i].Text=type==Ledger.Monthly?group.Length+" / 12개월   ·   "+String.Join(", ",group.Select(s=>s.Month+"월")):Path.GetFileName(group[0].PathName);
                names[i].ForeColor=Ink;
            }
            export.Enabled=edit.Enabled=ledger!=null;
            if(ledger==null)status.Text=files.Count+"개 선택됨. 남은 월별·일용직·사업소득 자료를 추가하세요.";
            else {status.Text="급여대장 12개월 · 일용직 "+(ledger.HasDaily?ledger.DayRecords+"건":"미입력")+" · 사업소득 "+(ledger.HasBusiness?ledger.BizRecords+"건":"미입력")+" · 기타소득 "+(ledger.HasOther?ledger.OtherRecords+"건":"미입력")+"   |   월별 집계를 저장할 수 있습니다.";RefreshGrid();tabs.SelectedIndex=1;}
        }catch(Exception e){Error(e);}
    }
    internal static string Num(long? x){return x.HasValue?x.Value.ToString("N0",CultureInfo.InvariantCulture):"";}
    void RefreshGrid(){
        preview.Rows.Clear();
        for(int m=1;m<=12;m++){
            var cells=new List<object>{m+"월"};cells.AddRange(PreviewCols.Select(c=>(object)Num(ledger.V[m,c])));preview.Rows.Add(cells.ToArray());
        }
    }
    void Edit(){using(var f=new EditForm(ledger))if(f.ShowDialog(this)==DialogResult.OK){amended=true;RefreshGrid();status.Text="보완값을 반영했습니다. 결과 엑셀을 저장하세요.";}}
    void SaveFile(){
        using(var box=new SaveFileDialog{Title="결과 엑셀 저장",Filter="Excel 통합 문서 (*.xlsx)|*.xlsx",FileName="최종결과물_"+(ledger.Year==0?"급여소득":ledger.Year.ToString())+".xlsx",DefaultExt="xlsx",AddExtension=true,OverwritePrompt=true}){
            if(box.ShowDialog(this)!=DialogResult.OK)return;
            try{Output.Save(box.FileName,ledger,files.Values,true);status.Text="저장 완료 · "+Path.GetFileName(box.FileName);MessageBox.Show(this,"결과를 저장했습니다.\n"+box.FileName+"\n\n원천에 없는 항목은 ‘작성 안내’에서 확인하세요.",Text,MessageBoxButtons.OK,MessageBoxIcon.Information);}catch(Exception e){Error(e);}
        }
    }
    void Error(Exception e){MessageBox.Show(this,e.Message,"파일 확인",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
}
class EditForm:Form {
    static readonly int[] cols=Ledger.ManualCols;
    Ledger ledger;
    DataGridView month=AppForm.Grid(),annual=AppForm.Grid();
    public EditForm(Ledger l){
        ledger=l;Text="인원·세액 보완";Font=new Font("맑은 고딕",10);StartPosition=FormStartPosition.CenterParent;
        Size=new Size(970,650);MinimumSize=new Size(720,550);AutoScaleMode=AutoScaleMode.Dpi;
        var panel=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(16),ColumnCount=1,RowCount=3};
        panel.RowStyles.Add(new RowStyle(SizeType.Absolute,57));panel.RowStyles.Add(new RowStyle(SizeType.Percent,100));panel.RowStyles.Add(new RowStyle(SizeType.Absolute,52));Controls.Add(panel);
        panel.Controls.Add(new Label{Text="근거 자료로 확인한 셀만 입력하세요. 빈칸은 미확인, 0은 확인한 무실적입니다.\n월별 인원과 퇴사 정산세액을 입력하세요. 월 합계가 검증된 경우 급여 세액은 자동으로 역산됩니다.",Dock=DockStyle.Fill},0,0);
        var tabs=new TabControl{Dock=DockStyle.Fill};panel.Controls.Add(tabs,0,1);
        var monthly=new TabPage("월별 입력");var yearly=new TabPage("신고서·연말 조정");var info=new TabPage("확인 사항");tabs.TabPages.AddRange(new[]{monthly,yearly,info});
        monthly.Controls.Add(month);yearly.Controls.Add(annual);
        info.Controls.Add(new TextBox{Dock=DockStyle.Fill,ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Text=String.Join("\r\n\r\n",new[]{"지급액계가 0원인 달은 공제가 있어도 급여 인원에서 제외합니다.","연간 급여 세액  "+AppForm.Num(l.Annual(5))+"원 / "+AppForm.Num(l.Annual(6))+"원","연간 퇴사 세액  "+AppForm.Num(l.Annual(9))+"원 / "+AppForm.Num(l.Annual(10))+"원"}.Concat(l.Notes))});
        AppForm.Column(month,"m","월",53,true);month.Columns[0].Frozen=true;
        foreach(int c in cols)AppForm.Column(month,"c"+c,Ledger.Labels[c-1],116,false);
        for(int m=1;m<=12;m++){var row=new List<object>{m+"월"};row.AddRange(cols.Select(c=>(object)AppForm.Num(l.V[m,c])));month.Rows.Add(row.ToArray());}
        for(int m=1;m<=12;m++)for(int t=0;t<2;t++)if(l.Net[m,t].HasValue){
            var cell=month.Rows[m-1].Cells["c"+(5+t)];cell.ReadOnly=true;
            cell.Style.BackColor=Color.FromArgb(233,240,239);cell.ToolTipText="월 합산세액 "+AppForm.Num(l.Net[m,t])+"원에서 퇴사 정산세액을 뺀 값입니다.";
        }
        month.CellEndEdit+=(sender,e)=>{
            if(e.RowIndex<0)return;
            int m=e.RowIndex+1;string key=month.Columns[e.ColumnIndex].Name;
            if(key!="c9" && key!="c10")return;
            int t=key=="c9"?0:1;
            if(!l.Net[m,t].HasValue)return;
            try{long? amount=Value(month.Rows[m-1].Cells[key].Value,m+"월 퇴사 세액",false);month.Rows[m-1].Cells["c"+(5+t)].Value=AppForm.Num(l.Net[m,t]-amount);}
            catch(FormatException){month.Rows[m-1].Cells["c"+(5+t)].Value="";}
        };
        AppForm.Column(annual,"addr","결과 셀",100,true);AppForm.Column(annual,"field","보완 항목",250,true);AppForm.Column(annual,"value","금액 (원)",180,false);
        for(int i=0;i<Ledger.ExtraKeys.Length;i++){string k=Ledger.ExtraKeys[i];annual.Rows.Add(k,Ledger.ExtraLabels[i],AppForm.Num(l.Extra[k]));}
        var bar=new FlowLayoutPanel{FlowDirection=FlowDirection.RightToLeft,Dock=DockStyle.Fill,Padding=new Padding(0,6,0,0)};
        var ok=new Button();AppForm.StyleButton(ok,"적용",true);var cancel=new Button{DialogResult=DialogResult.Cancel};AppForm.StyleButton(cancel,"취소");
        bar.Controls.Add(ok);bar.Controls.Add(cancel);panel.Controls.Add(bar,0,2);CancelButton=cancel;ok.Click+=(a,b)=>Apply();
    }
    static long? Value(object v,string label,bool person){
        string t=Convert.ToString(v).Trim();if(t=="")return null;long n;
        if(!long.TryParse(t,NumberStyles.AllowLeadingSign|NumberStyles.AllowThousands,CultureInfo.InvariantCulture,out n)||n>999999999999999L||n< -999999999999999L||(person && n<0))throw new FormatException(label+"에 올바른 정수를 입력하세요.");
        return n;
    }
    void Apply(){
        try{
            month.EndEdit();annual.EndEdit();
            var v=(long?[,])ledger.V.Clone();var extra=new Dictionary<string,long?>(ledger.Extra);
            for(int m=1;m<=12;m++)for(int j=0;j<cols.Length;j++){
                int c=cols[j];var x=Value(month.Rows[m-1].Cells[j+1].Value,m+"월 "+Ledger.Labels[c-1],c==2||c==7||c==21);

                v[m,c]=x;
            }
            for(int i=0;i<Ledger.ExtraKeys.Length;i++)extra[Ledger.ExtraKeys[i]]=Value(annual.Rows[i].Cells[2].Value,Ledger.ExtraLabels[i],false);
            for(int m=1;m<=12;m++)for(int t=0;t<2;t++)if(ledger.Net[m,t].HasValue)v[m,5+t]=ledger.Net[m,t]-v[m,9+t];

            ledger.V=v;ledger.Extra=extra;DialogResult=DialogResult.OK;
        }catch(Exception e){MessageBox.Show(this,e.Message,"보완값 확인");}
    }
}
class Program {
    [STAThread] static int Main(string[] args){
        if(args.Length>0 && args[0]=="--generate"){
            try{
                if(args.Length<14 || args.Length>17)throw new ArgumentException("--generate 원천 엑셀 12~15개 결과.xlsx");
                var sources=args.Skip(1).Take(args.Length-2).Select(Sheet.Read).ToList();
                Output.Save(args.Last(),Ledger.Build(sources),sources,false);return 0;
            }catch(Exception e){Console.Error.WriteLine(e.Message);return 1;}
        }
        Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);Application.Run(new AppForm(args));return 0;
    }
}
}
