using MosTrainer.Grading;
using MosTrainer.Models;

internal static class Scenarios
{
    public static int Count { get; private set; }
    public static void Run(Exam exam, object document, Action<string, bool> test,Action<int,bool> verified)
    {
        dynamic doc = document;
        void Expect(int question, bool expected)
        {
            Count++;
            var result = Grader.CheckQuestion(question - 1, exam.Tasks[question - 1], document);
            if(result.Passed==expected)verified(question,expected);
            test($"{exam.Id} Q{question} expected {expected}: {result.Message}", result.Passed == expected);
        }
        dynamic FindText(string text)
        {
            dynamic range=doc.Content;
            if (!range.Find.Execute(FindText:text)) throw new InvalidOperationException("Missing text: "+text);
            return range;
        }
        try
        {
            switch (exam.App, exam.ProjectNumber)
            {
                case ("excel", 2):
                case ("excel", 3):
                {
                    bool first = exam.ProjectNumber == 2;
                    dynamic src = doc.Worksheets["Bai 3"];
                    if (first)
                    {
                        src.Copy(After:doc.Sheets[doc.Sheets.Count]);
                        src = doc.Sheets[doc.Sheets.Count];
                        src.Name = "Bai 5";
                        Expect(4,true);
                    }
                    dynamic other = doc.Application.Workbooks.Add(-4167);
                    try
                    {
                        other.Worksheets[1].Name = "Sheet1";
                        other.Worksheets.Add(After:other.Worksheets[1]).Name = "Sheet2";
                        src.Copy(After:other.Worksheets[first ? 1 : 2]);
                        other.SaveAs(Path.Combine((string)doc.Path,first ? "BT2.xlsx" : "BAITAP2.xlsx"), 51, AddToMru:false);
                        Expect(first ? 5 : 6,true);
                        other.Worksheets[first ? 2 : 3].Range["A1"].Value2 = "incorrect";
                        Expect(first ? 5 : 6,false);
                        if (first)
                        {
                            for (int i=1; i<=3; i++) other.Worksheets[i].Tab.Color = i * 250;
                            Expect(7,true);
                            other.Worksheets[3].Tab.Color = 250;
                            Expect(7,false);
                        }
                    }
                    finally { other.Close(false); }
                    if (!first)
                    {
                        doc.Save();
                        Expect(8,true);
                        doc.Worksheets[1].Range["Z100"].Value2="unsaved";
                        Expect(8,false);
                    }
                    break;
                }
                case ("excel",4):
                {
                    string file=Path.Combine((string)doc.Path,"Excel.exportedUI");
                    File.WriteAllText(file,"<broken");
                    Expect(22,false);
                    File.WriteAllText(file,"<customUI><ribbon><qat><sharedControls><control idQ='x:FileNewDefault'/><control idQ='x:FileOpen'/></sharedControls></qat><tabs><tab idQ='x:TabDeveloper' visible='true'/></tabs></ribbon></customUI>");
                    Expect(22,true);
                    Expect(23,true);
                    File.WriteAllText(file,"<customUI><ribbon><tabs><tab idQ='x:TabDeveloper' visible='false'/></tabs></ribbon></customUI>");
                    Expect(22,false);
                    Expect(23,false);
                    string template=Path.Combine(Path.GetDirectoryName(exam.TemplatePath),"Calendar.xltx");
                    dynamic book=doc.Application.Workbooks.Add(template);
                    try
                    {
                        book.SaveAs(Path.Combine((string)doc.Path,"CalendarVer2016.xlsx"),51,AddToMru:false);
                        Expect(4,true);
                        for(int i=1;i<=12;i++)
                        {
                            dynamic month=book.Worksheets[i];
                            month.Range["B:B"].Font.Color=255;
                            month.Range["H:H"].Font.Color=255;
                            month.Tab.Color=new[]{5287936,255,65535,6299648}[(i-1)/3];
                        }
                        Expect(5,true);
                        book.Worksheets[8].Range["B5"].Font.Color=0;
                        Expect(5,false);
                        Expect(6,true);
                        book.Worksheets.Add().Name="New";
                        Expect(7,true);
                        doc.Worksheets["Yeu cau"].Copy(Before:book.Worksheets[1]);
                        Expect(8,true);
                        doc.Worksheets["Calendar"].Move(After:book.Worksheets[book.Worksheets.Count]);
                        Expect(9,true);
                        foreach(string tab in new[]{"Yeu cau","New","Calendar"}) book.Worksheets[tab].Tab.Color=65535;
                        Expect(10,true);
                        dynamic calendar=book.Worksheets["Calendar"], jan=book.Worksheets["January"];
                        calendar.Range["C15"].Value2="January";
                        Expect(11,false);
                        calendar.Range["C1"].Value2="January";
                        Expect(11,true);
                        calendar.Range["C150"].Value2="Teacher's Day";
                        Expect(12,true);
                        jan.Range["J1:K3"].Font.Underline=2;
                        Expect(13,true);
                        jan.Range["K14"].Value2="Last cell";
                        Expect(14,true);
                        jan.Range["A1:H14"].Font.Bold=true;
                        jan.Range["A1:H14"].Font.Italic=true;
                        Expect(15,true);
                        calendar.Range["D13"].Value2="Quotes:";
                        Expect(19,false);
                        for(int i=1;i<12;i++) calendar.Cells[13+i*14,4].Value2="Quotes:";
                        Expect(19,true);
                        book.Windows[1].DisplayFormulas=true;
                        Expect(20,true);
                        book.Windows[1].DisplayFormulas=false;
                        string output=Path.Combine((string)doc.Path,"CalendarVer2016.pdf");
                        calendar.Visible=-1;
                        calendar.Activate();
                        calendar.ExportAsFixedFormat(0,output);
                        Expect(26,true);
                        File.Delete(output);
                        Expect(26,false);
                    }
                    finally {book.Close(false);}
                    break;
                }
                case ("excel",6 or 7 or 8 or 9):
                {
                    int n=exam.ProjectNumber;
                    dynamic sheet=doc.Worksheets[n==6 ? 3:4];
                    int q=n switch {6=>4,7=>13,8=>7,_=>5};
                    if(n==6) {sheet.Range["A5:J5"].WrapText=true;sheet.Range["A3:J3"].Merge();}
                    if(n==8) sheet.Range["D:I"].ColumnWidth=12;
                    dynamic cols=sheet.Range[n==8 ? "A:C" : n==7 ? "C:C" : "D:D"];
                    cols.Columns.AutoFit();
                    Expect(q,true);
                    cols.ColumnWidth=4;
                    Expect(q,false);
                    if(n==7)
                    {
                        sheet.Range["B21:J21"].ClearContents();
                        dynamic table=sheet.ListObjects.Add(1,sheet.Range["B12:J20"],Type.Missing,1);
                        table.TableStyle="TableStyleMedium3";
                        table.ShowTotals=true;
                        table.ListColumns[9].TotalsCalculation=2;
                        Expect(17,false);
                        table.ListColumns[9].TotalsCalculation=1;
                        Expect(17,true);
                        Expect(18,false);
                        table.Unlist();
                        Expect(18,true);
                        sheet.Range["J21"].ClearContents();
                        Expect(18,false);
                    }
                    break;
                }
                case ("excel", 10):
                {
                    dynamic sheet = doc.Worksheets["Sao chép"];
                    sheet.Range["C5:H9"].Copy(sheet.Range["J5:O9"]);
                    Expect(5,true);
                    sheet.Range["O9"].Interior.Color=123457;
                    Expect(5,false);
                    sheet.Range["J11:O15"].FormulaR1C1 = sheet.Range["C5:H9"].FormulaR1C1;
                    Expect(6,true);
                    sheet.Range["O15"].Value2 = sheet.Range["O15"].Value2;
                    Expect(6,false);
                    sheet = doc.Worksheets["Chèn và xóa"];
                    sheet.Range["J:K"].Delete();
                    Expect(11,true);
                    sheet.Range["D5:D9"].Cut();
                    sheet.Range["G5:G9"].Insert(-4161);
                    Expect(12,true);
                    sheet.Range["J11:J21"].Insert(-4161);
                    Expect(14,true);
                    sheet.Range["J11"].Value2 = "STT";
                    for (int i=1; i<=10; i++) sheet.Cells[i+11,10].Value2 = i;
                    sheet.Range["J:J"].Insert(-4161,1);
                    Expect(16,true);
                    break;
                }
                case ("excel", 12):
                {
                    dynamic sheet = doc.Worksheets["Menu Items"];
                    sheet.Range["A5:D10"].Copy();
                    sheet.Range["F5:I10"].PasteSpecial(-4122);
                    Expect(7,true);
                    sheet.Range["G10:I10"].FormulaR1C1 = sheet.Range["B10"].FormulaR1C1;
                    Expect(8,true);
                    sheet.Range["H10"].Formula = "=SUM(H6:H8)";
                    Expect(8,false);
                    sheet.Columns[6].AutoFit();
                    Expect(12,true);
                    sheet.Rows[11].Insert(-4121,1);
                    Expect(13,true);
                    sheet.Range["I13:I19"].Insert(-4161,0);
                    Expect(14,true);
                    sheet.Range["J:K"].Insert(-4161,0);
                    Expect(15,true);
                    sheet.Range["L5"].Value2=2016;
                    sheet.Range["M5"].Value2=2017;
                    Expect(16,false);
                    sheet.Range["J5:K5"].Delete(-4159);
                    Expect(16,true);
                    sheet.Range["H13:H19"].Copy();
                    sheet.Range["I13:N19"].PasteSpecial(-4122);
                    Expect(19,true);
                    sheet.Range["H14"].AutoFill(sheet.Range["H14:N14"], 2);
                    Expect(20,true);
                    sheet.Range["H19"].AutoFill(sheet.Range["H19:N19"], 1);
                    Expect(21,true);
                    sheet.Range["N19"].Value2 = 0;
                    Expect(21,false);
                    sheet=doc.Worksheets["Unit Sold"];
                    for(int row=6;row<=29;row++)sheet.Cells[row,2].Value2=row-5;
                    Expect(22,true);
                    sheet.Range["B6:B29"].Borders.LineStyle=1;
                    Expect(22,false);
                    break;
                }
                case ("excel", 13):
                {
                    dynamic sheet = doc.Worksheets["Mexican"], src = doc.Worksheets["Canadian"];
                    var rows = File.ReadAllLines(Path.Combine(Path.GetDirectoryName(exam.TemplatePath), "MexicanData.csv"));
                    for (int i = 0; i < rows.Length; i++)
                    {
                        var values = rows[i].Split(',');
                        for (int j = 0; j < values.Length; j++)
                            sheet.Cells[3+i,1+j].Value2 = i > 0 && j >= 3 ? (object)double.Parse(values[j]) : values[j];
                    }
                    sheet.Rows[4].Insert(-4121,1);
                    Expect(3,true);
                    sheet.Range["C5:C10"].Insert(-4161);
                    Expect(4,true);
                    src.Range["A4:I4"].Copy(sheet.Range["A4:I4"]);
                    Expect(6,true);
                    sheet.Range["C4"].Font.Size=27;
                    Expect(6,false);
                    src.Range["I5"].Copy();
                    sheet.Range["I5:I10"].PasteSpecial(11);
                    Expect(7,true);
                    sheet.Range["I6"].Formula = "=SUM(E5:G5)";
                    Expect(7,false);
                    sheet.Range["I6"].Formula = "=SUM(E6:H6)";
                    Expect(7,false);
                    break;
                }
                case ("excel",28 or 29):
                {
                    bool qtr=exam.ProjectNumber==28;
                    dynamic chart=doc.Worksheets[4].ChartObjects(qtr?2:1).Chart;
                    chart.ChartColor=qtr?13:16;
                    Expect(qtr?12:6,true);
                    chart.ChartColor=11;
                    Expect(qtr?12:6,false);
                    break;
                }
                case ("excel",32 or 33):
                {
                    bool orders=exam.ProjectNumber==32;
                    for(int q=orders?14:9;q<=(orders?15:9);q++)
                    {
                        dynamic sheet=doc.Worksheets[orders?"Orders"+(q-13):"CellRange"];
                        dynamic data=sheet.Range[orders?"A1:F127":"A1:C58"];
                        data.Sort(Key1:sheet.Range[orders?"E2":"B2"],Order1:1,Header:1);
                        int group=orders?5:2;
                        data.Subtotal(group,q==14?-4106:-4157,new object[]{group+1});
                        Expect(q,true);
                        for(int row=2;row<=150;row++)
                        {
                            dynamic cell=sheet.Cells[row,group+1];
                            if(!cell.HasFormula)continue;
                            cell.Value2=cell.Value2;
                            break;
                        }
                        Expect(q,false);
                    }
                    break;
                }
                case ("excel",34):
                    doc.Worksheets[4].PageSetup.PrintArea="$A$2:$M$52";
                    Expect(8,true);
                    doc.BuiltinDocumentProperties["Title"].Value="Bài tập tại lớp tuần 12";
                    Expect(27,true);
                    break;
                case ("excel",36):
                {
                    doc.Worksheets["Score Report"].PageSetup.PrintTitleRows="$1:$4";
                    Expect(8,true);
                    dynamic pictures = doc.Worksheets["Score Report"].Shapes;
                    pictures[1].Title = "TDT";
                    pictures[2].Title = "CAIT";
                    doc.Worksheets[7].ChartObjects(1).ShapeRange[1].Title = "Pie Chart1";
                    Expect(17,true);
                    pictures[1].Title = "CAIT";
                    Expect(17,false);
                    break;
                }
                case ("excel",37):
                    doc.Worksheets["Regions"].Shapes[1].Title = "Sales";
                    doc.Worksheets["Regions"].Shapes[2].Title = "Toys";
                    Expect(5,true);
                    break;
                case ("word",3):
                    FindText("iPhone").Select();
                    Expect(1,!doc.Application.CommandBars.GetPressedMso("MinimizeRibbon"));
                    break;
                case ("word",14):
                {
                    dynamic w=doc.ActiveWindow;
                    bool original=w.DisplayRulers;
                    int zoom=w.View.Zoom.Percentage;
                    try
                    {
                        w.DisplayRulers=true;
                        Expect(8,false);
                        w.DisplayRulers=false;
                        Expect(8,true);
                        Expect(8,false);
                        w.View.Zoom.Percentage=200;
                        Expect(10,false);
                        w.View.Zoom.Percentage=100;
                        Expect(10,true);
                    }
                    finally {w.DisplayRulers=original;w.View.Zoom.Percentage=zoom;}
                    break;
                }
                case ("word",16):
                    foreach (string anchor in new[]{"Với mức giá hấp dẫn","Được mệnh danh","Nằm trên con đường"})
                        FindText(anchor).ParagraphFormat.SpaceAfter=12;
                    Expect(4,true);
                    FindText("Được mệnh danh").ParagraphFormat.SpaceAfter=10;
                    Expect(4,false);
                    break;
                case ("word",64):
                {
                    dynamic anchor=FindText("with a friend");
                    dynamic note=doc.Footnotes.Add(doc.Range(anchor.End,anchor.End),Text:"TAGS: Third Wave Coffee.");
                    Expect(1,true);
                    note.Range.Text="coffee";
                    Expect(1,false);
                    FindText("May sales report").Font.Underline=1;
                    Expect(9,true);
                    doc.Tables[1].Sort(ExcludeHeader:true,FieldNumber:2,SortOrder:0);
                    Expect(15,true);
                    doc.Tables[1].Title="May sales report";
                    doc.Tables[1].Descr="Delivery in May";
                    Expect(16,true);
                    FindText("THOJU").HighlightColorIndex=3;
                    Expect(17,true);
                    doc.Tables[2].ConvertToText(Separator:1);
                    Expect(25,true);
                    break;
                }
                case ("word",65):
                    doc.Bookmarks.Add("Jeju",FindText("đảo Jeju"));
                    Expect(6,true);
                    doc.PageSetup.Orientation=1;
                    Expect(7,true);
                    doc.Sections[1].PageSetup.Orientation=0;
                    Expect(30,true);
                    doc.Tables[1].Title="Mission";
                    doc.Tables[1].Descr="Price";
                    Expect(15,true);
                    doc.Tables[1].Columns.DistributeWidth();
                    Expect(17,true);
                    doc.Tables[1].Rows[4].Cells.Merge();
                    Expect(18,true);
                    FindText("cookware").Text="pan";
                    Expect(36,false);
                    FindText("cookware").Text="pan";
                    Expect(36,true);
                    break;
                case ("word",66):
                {
                    dynamic first=FindText("Sản phẩm"),last=FindText("16,560");
                    dynamic table=doc.Range(first.Start,last.End).ConvertToTable(Separator:1);
                    Expect(1,true);
                    Expect(2,false);
                    table.Sort(ExcludeHeader:true,FieldNumber:2,SortOrder:0);
                    Expect(2,true);
                    FindText("Sứ mệnh của chúng tôi").HighlightColorIndex=4;
                    Expect(17,true);
                    doc.Bookmarks.Add("Postscript",FindText("Tái bút"));
                    Expect(18,true);
                    FindText("Cafe Verona").Text="Caffe Verona";
                    Expect(21,true);
                    FindText("iPhone X").Text="iPhone 10";
                    Expect(31,false);
                    FindText("iPhone X").Text="iPhone 10";
                    Expect(31,true);
                    break;
                }
                case ("word",67):
                {
                    FindText("Bill Gates").HighlightColorIndex=4;
                    Expect(2,true);
                    FindText("IBM").Text="IBM®";
                    Expect(4,true);
                    FindText("Đoạn giới thiệu cũ cần loại bỏ.").Delete();
                    Expect(5,true);
                    doc.Sections[2].PageSetup.Orientation=1;
                    Expect(6,true);
                    doc.Tables[1].Rows[4].Cells.Merge();
                    Expect(8,true);
                    doc.Bookmarks.Add("Drinks",FindText("Đồ uống tại Starbucks"));
                    Expect(21,true);
                    FindText("3N2Đ").Text="3 ngày 2 đêm";
                    Expect(26,false);
                    FindText("3N2Đ").Text="3 ngày 2 đêm";
                    Expect(26,true);
                    doc.Bookmarks["MT"].Range.Delete();
                    Expect(35,true);
                    dynamic diagram=doc.Shapes.AddSmartArt(doc.Application.SmartArtLayouts[1]).SmartArt;
                    diagram.AllNodes[1].TextFrame2.TextRange.Text="iPhone 8";
                    diagram.AllNodes[2].TextFrame2.TextRange.Text="iPhone X";
                    Expect(24,true);
                    Expect(25,false);
                    foreach(dynamic style in doc.Application.SmartArtQuickStyles)
                        if (((string)style.Id).EndsWith("/quickstyle/simple5")) diagram.QuickStyle=style;
                    foreach(dynamic color in doc.Application.SmartArtColors)
                        if (((string)color.Id).EndsWith("/colors/colorful4")) diagram.Color=color;
                    Expect(25,true);
                    break;
                }
                case ("word",18):
                    doc.Content.ListFormat.ConvertNumbersToText();
                    Expect(10,true);
                    break;
                case ("word",31):
                {
                    dynamic obj = doc.Shapes.AddTextbox(1,20,20,172.8f,223.2f);
                    Expect(7,true);
                    obj.Height = 100;
                    Expect(7,false);
                    obj.TextFrame.TextRange.Text = "Phòng Deluxe King\rSố người: Tối đa 2 người lớn\rHướng: Hướng núi\rDiện tích phòng: 35m²\rSố giường: 1 giường King";
                    obj.TextFrame.TextRange.Font.Size = 10;
                    Expect(8,true);
                    obj.TextFrame.TextRange.Font.Size = 11;
                    Expect(8,false);
                    break;
                }
                case ("word",35):
                case ("word",37):
                case ("word",39):
                {
                    int n = exam.ProjectNumber;
                    if (n != 35)
                    {
                        dynamic region = doc.Content;
                        region.Find.Execute(FindText:n == 37 ? "Tên sản phẩm" : "Mã HS");
                        region = doc.Range(region.Start,doc.Content.End-1);
                        region.ConvertToTable(Separator:1);
                    }
                    dynamic table = doc.Tables[1];
                    if(n==39)Expect(1,true);
                    if(n==39)
                    {
                        table.Rows[1].Range.Font.Color=16777215;
                        Expect(3,true);
                        table.Cell(1,8).Range.Font.Color=0;
                        Expect(3,false);
                    }
                    if (n == 37)
                    {
                        for (int i=2;i<=table.Rows.Count;i++)
                            for (int j=2;j<=3;j++) table.Cell(i,j).Range.ParagraphFormat.Alignment = 2;
                        Expect(2,true);
                        table.Sort(ExcludeHeader:true, FieldNumber:1, SortOrder:1, FieldNumber2:3, SortOrder2:0);
                    }
                    else table.Sort(ExcludeHeader:true, FieldNumber:1, SortOrder:0);
                    Expect(n == 39 ? 5 : 3,true);
                    if(n==39)Expect(1,false);
                    table.Cell(2,2).Range.Text = "incorrect";
                    Expect(n == 39 ? 5 : 3,false);
                    if(n==39)
                    {
                        table.Rows.Add(table.Rows[1]);
                        table.Cell(1,6).Merge(table.Cell(1,8));
                        table.Cell(1,6).Range.Text="Điểm";
                        Expect(6,false);
                        table.Cell(1,6).Range.Text="ĐIỂM";
                        Expect(6,true);
                    }
                    if(n==37)
                    {
                        dynamic col=table.Columns.Add();
                        col.Cells[1].Range.Text="Bảo hành";
                        Expect(4,true);
                        col.Cells[2].Range.Text="12 tháng";
                        Expect(5,false);
                        col.Cells[2].Merge(col.Cells[col.Cells.Count]);
                        Expect(5,true);
                    }
                    break;
                }
                case ("word",48):
                {
                    dynamic toc = doc.TablesOfContents.Add(doc.Range(0,0),true,1,2);
                    foreach (dynamic p in doc.Paragraphs)
                        if (p.OutlineLevel == 2 && ((string)p.Range.Text).Trim() is "Năm 2017" or "Năm 2018")
                            doc.Range(p.Range.Start,p.Range.End-1).Text = ((string)p.Range.Text).Replace("Năm", "Giờ Trái Đất").Trim();
                    Expect(7,true);
                    Expect(8,false);
                    toc.Update();
                    Expect(8,true);
                    toc.Delete();
                    dynamic heading=FindText("Mục lục");
                    int start=heading.Paragraphs[1].Range.End;
                    toc=doc.TablesOfContents.Add(doc.Range(start,start),true,1,2);
                    toc.TabLeader=0;
                    Expect(6,true);
                    toc.TabLeader=1;
                    Expect(6,false);
                    toc.Delete();
                    void AddNote(string text,string note)
                    {
                        dynamic pos=FindText(text);
                        pos.Collapse(0);
                        doc.Footnotes.Add(pos,Text:note);
                    }
                    AddNote("Giờ Trái Đất","Tiếng Anh là Earth Hour");
                    AddNote("CO2","Khí Carbon Dioxide");
                    AddNote("El Niño","Sai");
                    Expect(2,false);
                    doc.Footnotes[4].Delete();
                    Expect(3,false);
                    AddNote("El Niño","Hiện tượng nước biển nóng lên");
                    Expect(2,true);
                    doc.Footnotes[3].Delete();
                    Expect(3,true);
                    doc.Footnotes[1].Delete();
                    AddNote("El Niño","Hiện tượng nước biển nóng lên");
                    Expect(3,false);
                    break;
                }
                case ("word",52):
                {
                    var labels=new[]{"Biểu trưng của Giờ Trái Đất","Đấu trường La Mã","Thành phố Hồ Chí Minh"};
                    for(int i=2;i>=0;i--)
                    {
                        dynamic image=i==0?doc.Shapes[1].Anchor:doc.InlineShapes[i].Range;
                        int start=image.Paragraphs[1].Range.End;
                        doc.Range(start,start).InsertAfter("Hình : "+labels[i]+"\r");
                        doc.Fields.Add(doc.Range(start+5,start+5),12,"Hình");
                    }
                    doc.Fields.Update();
                    Expect(2,true);
                    FindText(labels[2]).Text="Sai nội dung";
                    Expect(2,false);
                    break;
                }
                case ("powerpoint",1):
                {
                    while (doc.Slides.Count > 0) doc.Slides[1].Delete();
                    for (int i=1; i<=8; i++)
                    {
                        dynamic slide = doc.Slides.Add(i,12);
                        if (i == 1) continue;
                        dynamic box = slide.Shapes.AddTextbox(1,0,0,300,30);
                        box.TextFrame.TextRange.Text = "Slide " + i;
                        slide.TimeLine.MainSequence.AddEffect(box,1);
                    }
                    Expect(8,false);
                    for (int i=2; i<=8; i++)
                    {
                        dynamic slide = doc.Slides[i];
                        dynamic exit = slide.TimeLine.MainSequence.AddEffect(slide.Shapes[1],1);
                        exit.Exit = -1;
                    }
                    Expect(8,true);
                    dynamic student=doc.Slides[1].Shapes.AddTextbox(1,0,0,500,100);
                    student.TextFrame.TextRange.Text="Microsoft PowerPoint 2016\rHọ tên: Lê Văn Hùng";
                    Expect(1,false);
                    student.TextFrame.TextRange.Text+="\rTổ: 2";
                    Expect(1,true);
                    break;
                }
                case ("powerpoint",3):
                {
                    Directory.CreateDirectory(Path.Combine((string)doc.Path,"T2_HOTEN_MSSV"));
                    Expect(1,false);
                    Directory.CreateDirectory(Path.Combine((string)doc.Path,"T2_NguyenVanAn_123456"));
                    Expect(1,true);
                    while (doc.Slides.Count > 0) doc.Slides[1].Delete();
                    for (int i=1; i<=25; i++) doc.Slides.Add(i,2);
                    var headings = new CheckArgs(exam.Tasks[1].Checks[0]).List("texts");
                    for (int i=0;i<headings.Count;i++) doc.Slides[i+1].Shapes.Title.TextFrame.TextRange.Text = headings[i];
                    Expect(2,true);
                    var labels = new CheckArgs(exam.Tasks[13].Checks[0]).List("labels");
                    void Link(dynamic text, int target)
                    {
                        dynamic settings = text.ActionSettings[1];
                        settings.Action = 7;
                        settings.Hyperlink.SubAddress = $"{doc.Slides[target].SlideID},{target},Slide {target}";
                    }
                    for (int i=0;i<labels.Count;i++)
                    {
                        dynamic text = doc.Slides[1].Shapes.AddTextbox(1,0,50*i,500,40).TextFrame.TextRange;
                        text.Text = labels[i];
                        Link(text,new[]{2,3,7,13,18,22}[i]);
                        if (i==1) Expect(14,false);
                    }
                    Expect(14,true);
                    for (int i=2;i<=3;i++) Link(doc.Slides[i].Shapes.Title.TextFrame.TextRange,1);
                    Expect(15,true);
                    dynamic cover = doc.Slides.Add(1,1);
                    cover.Shapes.Title.TextFrame.TextRange.Text = "Bài giảng Powerpoint";
                    cover.Shapes.Placeholders[2].TextFrame.TextRange.Text = "Trường ĐH Tôn Đức Thắng\rTrung Tâm Tin Học";
                    Expect(17,true);
                    Expect(14,true);
                    Expect(15,true);
                    cover.Shapes.Placeholders[2].TextFrame.TextRange.Text = "Trường ĐH Tôn Đức Thắng Trung Tâm Tin Học";
                    Expect(17,false);
                    break;
                }
            }
        }
        catch (Exception ex) { test(exam.Id + " scenario: " + ex, false); }
    }
}
