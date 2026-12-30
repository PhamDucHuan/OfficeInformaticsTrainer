internal sealed partial class Extended
{
    dynamic SmartItem(dynamic items,string key)
    {
        int count=items.Count;
        for(int i=1;i<=count;i++)
        {
            dynamic item=items[i];
            if(((string)item.Name).Contains(key,StringComparison.OrdinalIgnoreCase))
                return item;
        }
        throw new InvalidOperationException("Missing SmartArt option "+key);
    }
    dynamic SheetDiagram(string name,string layout,string[] labels)
    {
        dynamic shape=Sheet(name).Shapes.AddSmartArt(SmartItem(doc.Application.SmartArtLayouts,layout),30,100,450,275);
        dynamic nodes=shape.SmartArt.AllNodes;
        for(int i=nodes.Count;i<labels.Length;i++)nodes.Add();
        for(int i=0;i<labels.Length;i++)nodes[i+1].TextFrame2.TextRange.Text=labels[i];
        return shape;
    }
    void Objects()
    {
        if(exam.App=="excel")switch(N)
        {
            case 6:
                dynamic cells=Sheet("bai 3").Range["A14:B15"];
                dynamic style=doc.Styles["Good"];
                style.Interior.Pattern=4000;
                style.Interior.Gradient.Degree=0;
                cells.Style="Good";
                Expect(35);
                cells.Interior.Gradient.Degree=90;
                Expect(35,false);
                break;
            case 26:
                var labels=Enumerable.Range(1,5).Select(i=>"Bai "+i).ToArray();
                SheetDiagram("bai 5","Basic Block List",labels);
                Expect(25);Expect(26,false);
                dynamic second=SheetDiagram("bai 5","Basic Process",labels);
                Expect(26);
                second.SmartArt.AllNodes[2].TextFrame2.TextRange.Text="Bai 9";
                Expect(26,false);
                break;
            case 28:
                Try("axes",()=>{
                    dynamic sheet=Sheet("Qtr2");
                    dynamic chart=sheet.ChartObjects().Count==0
                        ? Chart("Qtr2",51,"B6:B9","C6:C9","Coffee")
                        : sheet.ChartObjects(1).Chart;
                    for(int axis=1;axis<=2;axis++)
                    {
                        chart.Axes(axis).HasTitle=true;
                        chart.Axes(axis).AxisTitle.Text=axis==1?"Items":"Sales";
                        chart.Axes(axis).AxisTitle.Font.Size=13;
                    }
                    Expect(3);
                    chart.Axes(2).AxisTitle.Font.Size=12;
                    Expect(3,false);
                    dynamic series=chart.SeriesCollection().NewSeries();
                    series.Values=sheet.Range["F6:F9"];
                    series.Name="TOTAL";
                    series.Format.Fill.ForeColor.RGB=0x0080ff;
                    Expect(8);
                    series.Format.Fill.ForeColor.RGB=255;
                    Expect(8,false);
                    series.Format.Fill.ForeColor.RGB=0x0080ff;
                    series.Values=sheet.Range["E6:E9"];
                    chart.SeriesCollection(1).Values=sheet.Range["F6:F9"];
                    Expect(8,false);
                });
                Try("pictures",()=>{
                    dynamic s=Sheet("Results");
                    var pictures=new List<dynamic>();
                    foreach(dynamic item in s.Shapes)if(item.Type==13)pictures.Add(item);
                    while(pictures.Count<4)pictures.Add(s.Shapes.AddPicture(Picture(),0,-1,130,160,110,90));
                    dynamic p=pictures[1];
                    p.LockAspectRatio=0;p.Width=360;p.Height=216;
                    p.Top=pictures[0].Top;
                    pictures[2].Left=pictures[0].Left;
                    pictures[3].Left=p.Left+p.Width-pictures[3].Width;
                    Expect(16);
                    pictures[3].Left+=30;
                    Expect(16,false);
                });
                string[] coffee=Enumerable.Range(6,10).Select(i=>(string)Sheet("Qtr1").Cells[i,2].Value2).ToArray();
                dynamic art=SheetDiagram("Whole Year","Horizontal Multi-Level Hierarchy",coffee);
                art.Title="Coffee Items";Expect(19);
                art.Title="Wrong";Expect(19,false);
                break;
            case 29:
                dynamic area=Sheet("January").Range["H1:K2"];
                dynamic cloud=Sheet("January").Shapes.AddShape(179,area.Left+1,area.Top+1,180,43.2);
                cloud.TextFrame2.TextRange.Text="Rainfall";
                cloud.TextFrame2.TextRange.Font.Size=20;
                cloud.Fill.ForeColor.ObjectThemeColor=5;
                Expect(12);
                cloud.TextFrame2.TextRange.Font.Size=15;
                Expect(12,false);
                dynamic pyramid=SheetDiagram("Seattle","Pyramid List",new[]{"Unhealthy","Unhealthy for Sensitive Groups","Moderate","Good"});
                pyramid.SmartArt.Color=SmartItem(doc.Application.SmartArtColors,"Fill - Accent 3");
                Expect(13);
                pyramid.SmartArt.AllNodes[1].TextFrame2.TextRange.Text="Bad";Expect(13,false);
                break;
            case 32:
                dynamic grades=Sheet("Grades");
                dynamic icons=grades.Range["D2:D34"].FormatConditions.AddIconSetCondition();
                icons.IconSet=doc.IconSets[5];
                dynamic rules=grades.Range["A2:D34"].FormatConditions;
                dynamic condition=rules.Add(2,Formula1:"=$D2<6");
                condition.Interior.Color=65535;
                Expect(21);
                condition.Delete();
                rules.Add(2,Formula1:"=$D$2<6").Interior.Color=65535;
                Expect(21,false);
                break;
            case 39:
                Try("regions",()=>{
                    dynamic s=Sheet("Targets");
                    dynamic bars=Chart("Targets",60,"A6:A7","B6:B7","Targets by Region");
                    for(int j=1;j<=2;j++)
                    {
                        string col=j==1?"B":"C";
                        dynamic data=j==1?bars.SeriesCollection(1):bars.SeriesCollection().NewSeries();
                        data.Values=s.Range[col+"6:"+col+"7,"+col+"9"];
                        data.XValues=s.Range["A6:A7,A9"];
                    }
                    Expect(8);
                    bars.SeriesCollection(2).Values=s.Range["B6:B7,B9"];
                    Expect(8,false);
                });
                dynamic line=Chart("Tracker",4,"A2:A13","B2:B13","Tracker");
                dynamic pie=Chart("Tracker",-4102,"A2:A13","C2:C13","Pie");
                pie.Parent.Left=line.Parent.Left+line.Parent.Width+10;
                Expect(18);pie.Parent.Left=0;Expect(18,false);
                line.ChartStyle=3;line.ChartColor=15;
                Expect(19);line.ChartColor=10;Expect(19,false);
                break;
        }
        if(exam.App!="word")return;
        switch(N)
        {
            case 33:
            case 34:
            {
                dynamic layout=SmartItem(doc.Application.SmartArtLayouts,"Continuous Block Process");
                dynamic obj=doc.Shapes.AddSmartArt(layout,0,20,432,252,doc.Range(0,0));
                obj.WrapFormat.Type=0;
                dynamic art=obj.SmartArt;
                art.QuickStyle=SmartItem(doc.Application.SmartArtQuickStyles,N==33?"Inset":"Cartoon");
                art.Color=SmartItem(doc.Application.SmartArtColors,N==33?"4 to 5":"2 to 3");
                Expect(4);
                if(N==33)obj.Width=405;
                else obj.WrapFormat.Type=3;
                Expect(4,false);
                break;
            }
            case 39:
            {
                dynamic region=doc.Range(Find("Mã HS").Start,doc.Content.End-1);
                region.ConvertToTable(Separator:1);
                End().InsertAfter("\rBảng điểm chuẩn\r");
                dynamic scores=doc.Tables.Add(End(),2,2);
                scores.Cell(1,1).Range.Text="Sinh năm 2000";scores.Cell(1,2).Range.Text=">6.0";
                scores.Cell(2,1).Range.Text="Sinh năm 1999";scores.Cell(2,2).Range.Text=">7.0";
                Expect(9);
                scores.Cell(2,2).Range.Text="<7.0";Expect(9,false);
                scores.Cell(2,2).Range.Text=">7.0";
                doc.Bookmarks.Add("BDC",scores.Cell(1,1).Range);Expect(10,false);
                doc.Bookmarks.Add("BDC",scores.Range);Expect(10);
                doc.Hyperlinks.Add(doc.Range(0,0),SubAddress:"BDC",TextToDisplay:"Vui lòng click vào đây để xem điểm chuẩn");
                Expect(11);
                break;
            }
            case 40:
            {
                dynamic heading=Find("Giờ Trái Đất qua các năm");
                heading.Collapse(1);heading.InsertBreak(2);
                doc.Sections[1].PageSetup.DifferentFirstPageHeaderFooter=-1;
                doc.Sections[2].PageSetup.DifferentFirstPageHeaderFooter=0;
                doc.Sections[2].Headers[1].LinkToPrevious=false;
                doc.Sections[1].Headers[1].Range.Text="Giờ Trái Đất là gì? 01/01/2016";
                doc.Sections[2].Headers[1].Range.Text="Giờ Trái Đất qua các năm 01/01/2016";
                Expect(5);Expect(6);
                doc.Sections[2].Headers[1].Range.Text="Giờ Trái Đất qua các năm";
                Expect(6,false);
                doc.Sections[1].Headers[2].Range.Text="Không được có tiêu đề trang bìa";
                Expect(5,false);
                break;
            }
            case 42:
            {
                for(int j=doc.Sections.Count;j<3;j++)End().InsertBreak(2);
                foreach(int i in new[]{1,2,3})
                {
                    dynamic numbers=doc.Sections[i].Headers[1].PageNumbers;
                    numbers.Add();
                    numbers.RestartNumberingAtSection=true;
                    numbers.StartingNumber=i==3?6:i;
                }
                Expect(8);
                doc.Sections[2].Headers[1].PageNumbers.StartingNumber=5;
                Expect(8,false);
                break;
            }
            case 44:
            {
                for(int j=doc.Sections.Count;j<3;j++)End().InsertBreak(2);
                for(int i=1;i<=3;i++)
                {
                    dynamic section=doc.Sections[i];
                    section.PageSetup.DifferentFirstPageHeaderFooter=i==1?-1:0;
                    dynamic hdr=section.Headers[1];
                    if(i>1)hdr.LinkToPrevious=false;
                    hdr.Range.Text="Phần "+new[]{"Giới thiệu","Nội dung","Kết luận"}[i-1];
                    hdr.Range.Font.Italic=-1;hdr.Range.ParagraphFormat.Alignment=1;
                    dynamic border=hdr.Range.Paragraphs[1].Borders[-3];
                    border.LineStyle=1;border.Color=0x0080ff;
                    Expect(i);border.Color=255;Expect(i,false);
                }
                break;
            }
        }
    }
}
