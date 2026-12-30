using MosTrainer.Grading;
using MosTrainer.Models;

// These examples operate on a separate copy so that generating an answer never
// changes the state used by the untouched and formula regression tests.
internal sealed partial class Extended
{
    public static int Count { get; private set; }
    readonly Exam exam;
    readonly dynamic doc;
    readonly Action<string,bool> test;
    readonly Action<int,bool> record;
    int N=>exam.ProjectNumber;
    public Extended(Exam exam,object doc,Action<string,bool> test,Action<int,bool> record)
    {
        this.exam=exam; this.doc=doc; this.test=test; this.record=record;
    }
    void Expect(int q,bool valid=true)
    {
        Count++;
        var r=Grader.CheckQuestion(q-1,exam.Tasks[q-1],(object)doc);
        bool ok=r.Passed==valid && !r.Result.RequiresReview;
        if(ok)record(q,valid);
        test($"{exam.Id} Q{q} wanted {valid} : {r.Message}",ok);
    }
    void Try(string name,Action action)
    {
        try {action();}
        catch(Exception e){test($"{exam.Id} {name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault(l=>l.Contains("Extended"))}",false);}
    }

    public void Run()
    {
        Try("objects",Objects);
        if(exam.App=="excel")
        {
            Try("Excel",Excel);
            Try("formatting",FormatColumns);
            Try("print",PageExamples);
            Try("Saved copy",SaveCopy);
        }
        if(exam.App=="word")
        {
            Try("Word",Word);
            Try("document",DocumentExamples);
            Try("file formats",WordOutputs);
        }
        if(exam.App=="powerpoint")Try("PowerPoint",()=>PowerPoint());
    }

    // Only test plain save tasks. A Save As task must also match the requested name.
    void SaveCopy()
    {
        var steps=Enumerable.Range(1,exam.Tasks.Count).Where(q=>exam.Tasks[q-1].Checks.Count==1 &&
            new CheckArgs(exam.Tasks[q-1].Checks[0]).Str("mode")=="saved").ToList();
        if(steps.Count==0)return;
        foreach(int q in steps)
        {
            doc.BuiltinDocumentProperties["Comments"].Value="Practice copy "+q;
            Expect(q,false);
            doc.Save();
            Expect(q);
        }
    }

    string FileInCopy(string name)=>Path.Combine((string)doc.Path,name);
    string Picture()
    {
        string path=FileInCopy("test.png");
        if(!File.Exists(path))
        {
            using var pic=new Bitmap(112,72);
            using var g=Graphics.FromImage(pic);
            g.Clear(Color.Navy);
            g.FillEllipse(Brushes.Yellow,21,8,56,56);
            pic.Save(path,System.Drawing.Imaging.ImageFormat.Png);
        }
        return path;
    }
    dynamic Sheet(string name)=>doc.Worksheets[name];
    dynamic Table(string sheet,string address,string style)
    {
        dynamic s=Sheet(sheet);
        dynamic table=s.ListObjects.Add(1,s.Range[address],Type.Missing,1);
        table.TableStyle=style;
        return table;
    }
    void Totals(int q,object table,int first,int last)
    {
        dynamic t=table;
        t.ShowTotals=true;
        for(int i=first;i<=last;i++)t.ListColumns[i].TotalsCalculation=1;
        Expect(q);
        t.ListColumns[last].TotalsCalculation=2;
        Expect(q,false);
    }
    void Unlist(int q,string sheet)
    {
        dynamic s=Sheet(sheet);
        dynamic t=s.ListObjects[1];
        dynamic head=t.HeaderRowRange;
        t.Unlist();
        Expect(q);
        head.ClearContents();
        Expect(q,false);
    }
    void Bar(int q,string sheet,string cells,int fill)
    {
        dynamic cf=Sheet(sheet).Range[cells].FormatConditions.AddDatabar();
        cf.BarFillType=fill;
        cf.BarColor.Color=0x50b000;
        Expect(q);
        cf.BarColor.Color=255;
        Expect(q,false);
    }
    dynamic Chart(string sheet,int type,string labels,string values,string title)
    {
        dynamic s=Sheet(sheet);
        dynamic chart=s.ChartObjects().Add(50,50,320,240).Chart;
        chart.ChartType=type;
        while(chart.SeriesCollection().Count>0)chart.SeriesCollection(1).Delete();
        dynamic series=chart.SeriesCollection().NewSeries();
        series.Values=s.Range[values];
        series.XValues=s.Range[labels];
        chart.HasTitle=true;
        chart.ChartTitle.Text=title;
        return chart;
    }
    void GroupRows(int q,string sheet,string range,int group,int total,int fn,string dest=null)
    {
        dynamic s=Sheet(sheet);
        dynamic data=s.Range[range];
        data.Sort(Key1:data.Cells[2,group],Order1:1,Header:1);
        data.Subtotal(group,fn,new object[]{total});
        if(dest!=null) Sheet(dest).Shapes.AddPicture(Picture(),0,-1,5,q*5,112,72);
        Expect(q);
        for(int row=data.Row+1; row<180;row++)
        {
            dynamic cell=s.Cells[row,total];
            if(!((string)Convert.ToString(cell.Formula)).Contains("SUBTOTAL("))continue;
            string formula=cell.Formula;
            cell.Value2=cell.Value2;
            Expect(q,false);
            cell.Formula=formula;
            break;
        }
        s.Range[range.Split(':')[0]].CurrentRegion.RemoveSubtotal();
    }
    void PrintPdf(int q,object target,string name)
    {
        dynamic page=target;
        page.ExportAsFixedFormat(0,FileInCopy(name));
        Expect(q);
        File.WriteAllText(FileInCopy(name),"invalid");
        Expect(q,false);
    }
    void Excel()
    {
        switch(N)
        {
            case 1:
                foreach(var (q,name,header,area) in new[]{(7,"Bai 1","A3:H3","A3:H8"),(14,"Bai 2","A5:K5","A5:K10"),(21,"Bai 3","A3:J3","A3:J8")})
                {
                    dynamic s=Sheet(name);
                    s.Range[header].Font.Bold=true;
                    s.Range[header].HorizontalAlignment=-4108;
                    s.Range[area].Borders.LineStyle=1;
                    Expect(q);
                    s.Range[header].HorizontalAlignment=-4131;
                    Expect(q,false);
                }
                break;
            case 2:
                Try("PDF sheet",()=>PrintPdf(25,(object)Sheet("Yeu cau"),"trang tinh hien hanh.pdf"));
                Try("PDF book",()=>PrintPdf(26,(object)doc,"ToanBo.pdf"));
                dynamic other=doc.Application.Workbooks.Add(-4167);
                try
                {
                    other.Worksheets[1].Name="Sheet1";
                    Sheet("Bai 3").Copy(After:other.Sheets[1]);
                    other.SaveAs(FileInCopy("BT2.xlsx"),51,AddToMru:false);
                    doc.Save();
                    Expect(12);
                    other.Sheets[1].Range["A1"].Value2=99;
                    Expect(12,false);
                }
                finally{other.Close(false);}
                break;
            case 3:
            {
                dynamic s=Sheet("bai 4"),images=Sheet("HINH");
                s.Activate();
                dynamic pic=images.Shapes.AddPicture(Picture(),0,-1,10,10,110,70);
                s.Range["A6:F10"].Select();
                pic.Title="phieu"; Expect(9); pic.Title="incorrect"; Expect(9,false);
                dynamic next=images.Shapes.AddPicture(Picture(),0,-1,10,85,110,70);
                s.Cells.SpecialCells(11).Select();
                next.Title="Last Cell"; Expect(10); next.Title="incorrect"; Expect(10,false);
                break;
            }
            case 5:
                PrintPdf(14,(object)doc,"CLC_BTVN_Excel_Tuan3.pdf");
                break;
            case 6:
            {
                dynamic t=Table("bai 2","A5:F11","TableStyleMedium3");
                Expect(19);
                t.TableStyle="TableStyleMedium4";Expect(19,false);
                t.TableStyle="TableStyleMedium3";
                Totals(24,(object)t,6,6);
                dynamic s=Sheet("bai 3");
                s.Range["A6:C6"].WrapText=true;
                s.Range["A6:C6"].HorizontalAlignment=-4108;
                s.Range["A6:C6"].Font.Bold=true;
                Expect(32);
                s.Range["B6"].Font.Bold=false;
                Expect(32,false);
                Totals(33,(object)Table("bai 3","A6:J10","TableStyleMedium3"),5,9);
                Unlist(39,"bai 4");
                dynamic title=Sheet("bai 4").Range["C4:F4"];
                title.Merge();
                title.Value2="BẢNG ĐƠN GIÁ PHÒNG";
                title.HorizontalAlignment=-4108;
                title.Font.Bold=true;
                title.RowHeight=30;
                Expect(40);
                title.UnMerge();
                Expect(40,false);
                break;
            }
            case 8:
            {
                dynamic s=Sheet("Population"),area=s.Range["A12:E14"];
                area.Interior.Pattern=13;
                area.Interior.PatternThemeColor=6;
                Expect(5);
                area.Interior.Pattern=14;
                Expect(5,false);
                Totals(14,(object)Table("Orders","A1:I63","TableStyleMedium4"),9,9);
                Unlist(19,"AirReport");
                s.Activate();
                doc.Styles.Add("MyStyle",s.Range["E14"]);
                s.Range["I8:I11"].Style="MyStyle";
                Expect(6);
                s.Range["I10"].Font.Italic=true;
                Expect(6,false);
                break;
            }
            case 9:
            {
                Unlist(17,"Mexican");
                dynamic source=Sheet("Canadian").Range["D2"];
                Sheet("Canadian").Activate();
                doc.Styles.Add("NewTitle",source);
                Expect(10);
                source.Font.Size=37;
                Expect(10,false);
                dynamic area=Sheet("US").Range["A4:M6"];
                area.Interior.Pattern=4000;
                area.Interior.Gradient.Degree=90;
                area.Interior.Gradient.ColorStops[2].ThemeColor=7;
                Expect(3);
                area.Interior.Gradient.Degree=0;
                Expect(3,false);
                break;
            }
            case 11:
            case 12:
            {
                dynamic s=Sheet(N==11?"Sao chép":"Menu Items");
                dynamic to=s.Range[N==11?"J5:O9":"B5:D9"];
                if(N==11)s.Range["C5:H9"].Copy(to);
                else
                {
                    s.Range["C13:E17"].Copy();
                    to.PasteSpecial(7);
                    doc.Application.CutCopyMode=false;
                }
                Expect(N==11?1:5);
                to.Cells[1,1].Font.Size=33;
                Expect(N==11?1:5,false);
                break;
            }
            case 17:
            {
                dynamic area=Sheet("INTRODUCTION").Range["G6:G7"];
                area.FormulaR1C1="=AVERAGE(RC1:RC3)";
                Expect(2);
                area.Cells[1,1].Formula="=6";
                Expect(2,false);
                break;
            }
            case 26:
            {
                dynamic c=Chart("bai 1",51,"B4:B6","C4:C6","THÀNH TIỀN");
                Expect(1);
                c.ChartTitle.Text="SỐ LƯỢNG";
                Expect(1,false);
                dynamic s=Sheet("bai 2");
                dynamic data=Chart("bai 2",51,"B5:B6","C5:C6","THÀNH TIỀN").SeriesCollection(1);
                Expect(5,false);
                data.Values=new double[]{105000,64000};
                data.XValues=new string[]{"Xà bông LifeBoy","Súp Knor"};
                Expect(5);
                dynamic pic=s.Shapes.AddPicture(Picture(),0,-1,s.Range["A3"].Left,s.Range["A3"].Top,110,70);
                Expect(23);pic.Top+=50;Expect(23,false);
                dynamic ribbon=s.Shapes.AddShape(34,50,20,250,60);
                ribbon.TextFrame2.TextRange.Text="BẢNG THỐNG KÊ NĂM 2016";
                ribbon.TextFrame2.TextRange.Font.Fill.ForeColor.RGB=16777215;
                ribbon.Fill.ForeColor.RGB=255;
                Expect(27);ribbon.Fill.ForeColor.RGB=0;Expect(27,false);
                break;
            }
            case 27:
            {
                dynamic s=Sheet("bai 4");
                dynamic lines=s.Range["C33:F33"].SparklineGroups.Add(1,"'bai 4'!C5:F32");
                lines.Points.Markers.Visible=true;
                lines.SeriesColor.ThemeColor=10;
                lines.SeriesColor.TintAndShade=-.25;
                Expect(15);
                lines.Points.Highpoint.Visible=true;
                Expect(15,false);
                dynamic bars=s.Range["I5:I8"].SparklineGroups.Add(2,"'bai 4'!C5:F8");
                bars.Points.Negative.Visible=true;
                bars.Points.Negative.Color.Color=255;
                bars.SeriesColor.ThemeColor=6;
                bars.SeriesColor.TintAndShade=.4;
                Expect(16);
                bars.Points.Negative.Color.Color=65535;
                Expect(16,false);
                break;
            }
            case 28:
            {
                foreach(var (q,kind,labels,data) in new[]{(1,-4102,"B6:B9","F6:F9"),(2,5,"B10:B15","F10:F15")})
                {
                    dynamic series=Chart("Qtr1",kind,labels,data,"Coffee").SeriesCollection(1);
                    series.ApplyDataLabels();
                    series.DataLabels().ShowPercentage=true;
                    Expect(q);
                    series.DataLabels().ShowPercentage=false;
                    Expect(q,false);
                }
                break;
            }
            case 30:
                Bar(8,"Bai1","G6:G11",1);
                Bar(21,"Bai 2","M6:M35",0);
                dynamic rule=Sheet("Bai1").Range["A6:B11"].FormatConditions.Add(2,Type.Missing,"=$G6<180");
                rule.Interior.Color=16711680;
                Expect(10);rule.Interior.Color=255;Expect(10,false);
                GroupRows(28,"PhieuGN","A5:M35",4,13,-4157,"KETQUA 2");
                GroupRows(29,"PhieuGN","A5:M35",8,13,-4106,"KETQUA 2");
                break;
            case 31:Bar(8,"Bai 1","P4:P68",1);break;
            case 32:
            {
                dynamic from=Sheet("Grades").Range["A1:D34"],to=Sheet("Sort");
                foreach(int q in new[]{1,2,3})
                {
                    int col=1+(q-1)*5;
                    dynamic block=to.Cells[1,col].Resize[34,4];
                    from.Copy(block);
                    for(int i=1;i<=4;i++)block.Columns[i].ColumnWidth=from.Columns[i].ColumnWidth;
                    if(q==3)block.Sort(Key1:block.Cells[2,3],Order1:1,Key2:block.Cells[2,4],Order2:2,Header:1);
                    else block.Sort(Key1:block.Cells[2,q==1?3:4],Order1:q,Header:1);
                    Expect(q);block.Columns[1].ColumnWidth=43;Expect(q,false);
                }
                break;
            }
            case 33:Bar(12,"Inventory","J10:J59",0);break;
            case 37:PrintPdf(4,(object)doc,"HomeWork_W12.pdf");break;
            case 38:GroupRows(8,"CAIT","A3:I97",5,9,-4157);break;
            case 40:
            {
                dynamic area=Sheet("Book List").Range["A2:A6"];
                area.WrapText=true;
                foreach(dynamic cell in area.Cells)
                {
                    string text=cell.Value2;
                    int split=text.IndexOf(' ');
                    cell.Value2=text.Remove(split,1).Insert(split,"\n");
                }
                Expect(1);area.Cells[1,1].Value2="wrong\ntext";Expect(1,false);
                Sheet("MOS Result").ListObjects[1].Unlist();
                Expect(25);
                GroupRows(26,"MOS Result","A6:K78",1,11,-4136,"RESULT");
                GroupRows(27,"MOS Result","A6:K78",1,11,-4139,"RESULT");
                GroupRows(28,"MOS Result","A6:K78",9,11,-4106,"RESULT");
                break;
            }
        }
    }
}
