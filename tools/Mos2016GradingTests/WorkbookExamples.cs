internal sealed partial class Extended
{
    void MergeTitle(object range)
    {
        dynamic cells=range;
        cells.Merge();
        cells.HorizontalAlignment=-4108;
    }
    void FormatColumns()
    {
        switch(N)
        {
            case 5:
                foreach(dynamic sheet in doc.Worksheets)sheet.Visible=-1;
                Expect(1);
                Sheet("Sheet1").Name="Bao Cao Quy";Sheet("Sheet2").Name="Phan Tich Bao Cao";Expect(2);
                Sheet("Bao Cao Quy").Copy(Before:Sheet("Yeu cau"));
                doc.ActiveSheet.Name="Luu Tru";Expect(3);
                Sheet("Luu Tru").Visible=0;Expect(4);
                Sheet("Bao Cao Quy").Range["Tong_hop"].Font.Bold=true;Expect(5);
                Sheet("Bao Cao Quy").UsedRange.SpecialCells(-4144).Font.Italic=true;Expect(6);
                foreach(string name in new[]{"Bao Cao Quy","Phan Tich Bao Cao"})
                {
                    dynamic font=Sheet(name).UsedRange.Font;
                    font.Name="Arial";font.Size=13;font.Color=255;
                }
                Expect(7);
                break;
            case 6:
            {
                dynamic s=Sheet("bai 1");
                s.Range["A5:J5"].WrapText=true;Expect(1);
                s.Range["A5:J5"].HorizontalAlignment=-4108;Expect(2);
                MergeTitle((object)s.Range["A3:J3"]);Expect(3);
                s.Range["C7:C11"].NumberFormat="dd/mm/yy";Expect(5);
                s.Range["C5"].Orientation=90;Expect(6);
                s.Range["H5"].Orientation=-90;Expect(7);
                s=Sheet("bai 2");
                s.Rows[3].RowHeight=40;Expect(10);
                dynamic t=s.ListObjects[1];
                t.ShowTableStyleRowStripes=false;Expect(20);
                t.ShowAutoFilter=false;Expect(22);
                t.ShowHeaders=false;Expect(23);
                t.AlternativeText="Phiếu";
                t.Summary="Phiếu giao nhận";
                Expect(25);t.Summary="Sai";Expect(25,false);
                t.ShowHeaders=true;Expect(26);
                dynamic header=s.Range["A5:F5"];
                header.Style="Heading 3";Expect(12);
                header.Font.Size=10;
                header.Interior.Color=65535;
                header.Font.Color=8388736;Expect(13);
                s.Range["G16:G18"].NumberFormat="_($* #,##0.0_);_($* (#,##0.0);_($* \"-\"_);_(@_)";Expect(16);
                s=Sheet("bai 3");
                dynamic merged=s.Range["A4:J4"];
                merged.RowHeight=30;Expect(29);
                MergeTitle((object)merged);
                merged.Font.Bold=true;merged.Font.Size=20;Expect(30);
                header=s.Range["A6:J6"];
                header.WrapText=true;header.Font.Bold=true;
                header.HorizontalAlignment=-4108;header.VerticalAlignment=-4108;Expect(31);
                s.Range["A14:B15"].Style="Good";s.Range["G14:H14"].Style="Good";Expect(34);
                break;
            }
            case 7:
            {
                dynamic s=Sheet("bai 1");
                s.Rows[3].RowHeight=40;s.Rows[15].RowHeight=40;Expect(1);
                MergeTitle((object)s.Range["A3:H3"]);Expect(2);
                s.Range["A3"].Font.Size=20;s.Range["A3"].Font.Bold=true;Expect(3);
                dynamic h=s.Range["A5:H5"];
                h.WrapText=true;Expect(4);
                h.HorizontalAlignment=-4108;Expect(5);
                h.Interior.Color=65535;h.Font.Color=255;h.Font.Bold=true;Expect(6);
                s.Range["A16:D22"].Style="Accent2";Expect(9);
                doc.Styles["Accent2"].Font.Size=10;Expect(10);
                dynamic second=Sheet("bai 2");
                dynamic table=Table("bai 2","B12:J21","TableStyleMedium3");Expect(12);
                second.Rows[10].RowHeight=40;second.Rows[11].RowHeight=4;Expect(14);
                table.ShowTableStyleRowStripes=false;Expect(15);
                break;
            }
            case 8:
            {
                dynamic s=Sheet("Population");
                s.Range["A1:I1"].Style="Title";Expect(2);
                s.Range["A4:I6"].Style="Accent5";Expect(3);
                s.Range["A4:I6"].Font.Color=6299648;Expect(4);
                s.Rows[1].RowHeight=40;s.Range["3:6"].RowHeight=20;s.Range["7:14"].RowHeight=15;Expect(8);
                s=Sheet("Orders");
                s.Range["C2:D63"].NumberFormat="dd/mm/yy";Expect(9);Expect(10);
                s.Range["A1:I1"].Style="Heading 1";Expect(11);
                dynamic table=s.ListObjects[1];
                table.ShowAutoFilter=false;table.ShowTableStyleRowStripes=false;Expect(12);
                table.AlternativeText="Order";table.Summary="2018";Expect(15);
                s=Sheet("AirReport");
                s.Range["C4"].WrapText=true;Expect(18);
                s.Range["A20:A21"].EntireRow.Hidden=true;Expect(20);
                s.Range["J1"].EntireColumn.Hidden=true;Expect(21);
                s=Sheet("Data");s.Range["A1"].Font.Bold=true;
                s.Range["A1"].HorizontalAlignment=-4108;s.Range["A3:J4"].Font.Bold=true;
                s.Range["D3"].Orientation=90;s.Range["F5:F13"].NumberFormat="#,##0 \"VNĐ\"";Expect(22);
                s.Range["D3"].Orientation=-90;Expect(22,false);
                break;
            }
            case 9:
            {
                dynamic s=Sheet("US");
                s.Range["A1:M3"].Interior.Color=5296274;Expect(2);
                s.Rows[1].RowHeight=15;s.Range["4:6"].RowHeight=15;Expect(4);
                s.Range["I:L"].ColumnWidth=13;Expect(6);
                s.Range["E7:H28"].NumberFormat="$#,##0.00";Expect(7);
                s.Range["N1:Q1"].EntireColumn.Hidden=false;Expect(8);
                s=Sheet("Canadian");
                dynamic table=Table("Canadian","A4:I11","TableStyleLight4"); Expect(11);
                s.Range["C1"].EntireColumn.Hidden=true;Expect(12);
                table.AlternativeText="Canadian Sales";Expect(13);
                s.Range["D2"].Style="NewTitle";Expect(14);
                table.ShowTableStyleRowStripes=false;Expect(15);
                MergeTitle((object)s.Range["A2:I2"]);Expect(18);
                break;
            }
            case 19:
            {
                dynamic s=Sheet("bai 1");
                s.Range["5:9"].RowHeight=20;Expect(7);
                s.Columns[2].ColumnWidth=25;s.Columns[11].ColumnWidth=25;s.Range["C:J"].ColumnWidth=12;Expect(8);
                dynamic t=Table("bai 2","A6:G13","TableStyleMedium6");Expect(13);
                t.ShowTableStyleRowStripes=false;t.ShowTableStyleColumnStripes=true;Expect(14);
                break;
            }
            case 22:
            case 23:
                Sheet("bai 2").Activate();doc.Windows[1].DisplayFormulas=true;
                Expect(N==22?13:14);
                doc.Windows[1].DisplayFormulas=false;Expect(N==22?13:14,false);
                if(N==22)
                {
                    Sheet("bai 3").Rows[3].RowHeight=30;Expect(15);
                    Sheet("bai 4").Range["G6:H12"].NumberFormat="$#,##0.0";Expect(26);
                }
                else
                {
                    dynamic s=Sheet("bai 1");
                    s.Range["I12"].Value2="Tổng cộng";s.Range["J12"].Value2="Điểm chuẩn";s.Range["K12"].Value2="Kết quả";Expect(1);
                }
                break;
            case 38:
                Sheet("CAIT").Range["H:I"].ColumnWidth=15;Expect(1);
                Sheet("CAIT").Rows[3].RowHeight=25;Expect(2);
                Sheet("CAIT").Range["A65:A67"].EntireRow.Hidden=true;Expect(3);
                Sheet("Questions").Visible=-1;Expect(6);
                Table("bt1","A4:I87","TableStyleLight17");Expect(9);
                MergeTitle((object)Sheet("bt1").Range["A2:I2"]);Expect(10);
                Sheet("bt1").Range["I5:I87"].NumberFormat="#,##0";Expect(11);
                dynamic advisors=Sheet("Faculty Advisors");
                advisors.Range["J4"].Value2="Email";Expect(15);
                advisors.Hyperlinks.Add(advisors.Range["B2"],"https://www.coffeebean.com.vn",TextToDisplay:"URL");Expect(17);
                advisors.Move(Before:doc.Sheets[1]);Expect(18);
                Table("Targets","A5:M25","TableStyleMedium2");Expect(21);
                Sheet("Targets").ListObjects[1].ShowTotals=true;Expect(22);
                break;
            case 40:
                dynamic emp=Sheet("Employees");
                emp.Range["C3"].Value2="FullName";Expect(8);
                emp.Activate();doc.Windows[1].FreezePanes=false;
                emp.Range["A4"].Select();doc.Windows[1].FreezePanes=true;Expect(10);
                emp.Range["A15"].Hyperlinks.Delete();Expect(13);
                dynamic sales=Sheet("Sales");
                dynamic list=sales.ListObjects[1];
                list.TableStyle="TableStyleMedium3";Expect(14);
                list.ShowTableStyleRowStripes=true;Expect(15);
                sales.Range["B4:B8"].NumberFormat="0.000";Expect(16);
                list.Unlist();Expect(18);
                break;
        }
    }
    static void Margins(dynamic page,double top,double side)
    {
        page.TopMargin=top;page.BottomMargin=top;
        page.LeftMargin=side;page.RightMargin=side;
    }
    static void Fit(dynamic page,int high)
    {
        page.Zoom=false;page.FitToPagesWide=1;page.FitToPagesTall=high;
    }
    void PageExamples()
    {
        if(N is 34 or 35)
        {
            bool a=N==34;
            dynamic s=Sheet("Bai 1"),p=s.PageSetup;
            p.PrintTitleRows="$4:$4";Expect(1);
            if(a){p.PrintTitleColumns="$A:$B";Expect(2);Expect(3);}
            p.PrintArea=a?"$A$4:$E$10":"$A$2:$G$20";
            p.PrintGridlines=true;p.PrintHeadings=true;
            Expect(a?4:2);
            p.PrintArea="";
            p.Orientation=1;p.PaperSize=1;Margins(p,54,18);
            Expect(a?6:5);
            p=Sheet(a?"Bai 4":"Bai 2").PageSetup;
            p.DifferentFirstPageHeaderFooter=true;
            p.LeftHeader="&D";p.CenterHeader="&F";p.RightHeader="&P";p.LeftFooter="&A";
            Expect(a?14:7);p.HeaderMargin=28.8;p.FooterMargin=36;Expect(a?15:8);
            if(a)
            {
                p=Sheet("Bai 2").PageSetup;p.Orientation=2;p.PaperSize=9;
                Fit(p,1);Expect(9);
                p=Sheet("Bai 3").PageSetup;
                p.PrintArea="$A$2:$M$52";Expect(11);p.Zoom=55;Expect(12);
                p=Sheet("Bai 5").PageSetup;
                p.LeftHeader=p.CenterHeader=p.RightHeader=p.LeftFooter=p.CenterFooter=p.RightFooter="";
                Expect(17);
                p.LeftHeader="Nguyễn Anh";p.CenterHeader="&P";p.RightHeader="&D";Expect(18);
                p.RightFooter="&F";Expect(19);
                p.Orientation=2;Margins(p,90,108);
                p.HeaderMargin=50.4;p.FooterMargin=50.4;Expect(20);
                Fit(p,1);Expect(21);
            }
            else {doc.BuiltinDocumentProperties["Title"].Value="12345678";Expect(11);}
            doc.RemovePersonalInformation=true;Expect(a?26:10);
            s.Activate();
            s.HPageBreaks.Add(s.Cells[a?22:21,1]);
            s.PageSetup.Zoom=false;
            s.PageSetup.FitToPagesWide=1;
            Sheet("KETQUA").Shapes.AddPicture(Picture(),0,-1,10,10,120,80);
            doc.Windows[1].View=2;
            Expect(a?5:3);
            doc.Windows[1].View=1;
            Expect(a?5:3,false);
        }
        if(N==36)
        {
            dynamic s=Sheet("JanFeb"),page=s.PageSetup;
            page.Orientation=2;page.PaperSize=1;Fit(page,2);
            PrintPdf(1,(object)s,"JanFeb1.pdf");
            page.PaperSize=9;page.Zoom=88;Margins(page,72,72);
            PrintPdf(2,(object)s,"JanFeb2.pdf");
            page.PaperSize=11;page.Orientation=1;Margins(page,64.8,21.6);
            page.HeaderMargin=28.8;page.FooterMargin=28.8;Expect(3);
            page.CenterFooter="Page &P of &N";Expect(4);
            page.PrintTitleColumns="$A:$B";Expect(5);
            page.PrintGridlines=true;
            page.PaperSize=9;
            page.Zoom=false;page.FitToPagesWide=2;page.FitToPagesTall=2;
            foreach(int zoom in new[]{100,95,90,85,80,75,105,110,115,120,125,130})
            {
                if(page.Pages.Count==4)break;
                page.Zoom=zoom;
            }
            Expect(6);
            PrintPdf(7,(object)s,"JanFeb3.pdf");
            s=Sheet("Score Report");page=s.PageSetup;
            page.Orientation=2;page.PaperSize=9;Fit(page,1);Expect(9);
            page.LeftHeader="Trần An";page.CenterHeader="&D";page.RightHeader="&P / &N";Expect(11);
            page.PrintHeadings=true;
            PrintPdf(12,(object)s,"Score Report 1.pdf");
            s=Sheet("Menu Items ");page=s.PageSetup;
            page.PrintArea="$F$1:$O$3,$A$4:$O$5";Expect(13);
            page.PrintArea="";
            page.LeftHeader=page.CenterHeader=page.RightHeader=page.LeftFooter=page.CenterFooter=page.RightFooter="";
            Fit(page,1);
            PrintPdf(14,(object)s,"Menu Items1.pdf");
            doc.RemovePersonalInformation=true;Expect(16);
            doc.BuiltinDocumentProperties["Title"].Value="Week 12 In Class";Expect(18);
        }
        if(N==37)
        {
            dynamic p=Sheet("Yeu cau").PageSetup;
            p.CenterHeader="&F";Margins(p,43.2,18);p.HeaderMargin=14.4;p.FooterMargin=14.4;
            Fit(p,1);p.CenterFooter="Page &P of &N";Expect(1);
            p=Sheet("Inventory").PageSetup;p.Orientation=2;p.PaperSize=9;Margins(p,54,18);
            p.PrintTitleRows="$9:$9";p.CenterFooter="Page &P of &N";Fit(p,2);Expect(2);
            p=Sheet("Regions").PageSetup;
            p.PrintArea="$A$1:$E$32";p.PrintGridlines=true;p.PrintHeadings=true;Margins(p,72,72);
            p.CenterFooter="Page &P of &N";Expect(3);
            doc.RemovePersonalInformation=true;Expect(6);
            doc.BuiltinDocumentProperties["Content status"].Value="Done";Expect(7);
        }
        if(N==39)
        {
            Sheet("Inventory").ListObjects[1].Unlist();Expect(1);
            Sheet("Inventory").PageSetup.PrintTitleRows="$4:$4";Expect(7);
            Sheet("Targets").PageSetup.CenterFooter="Page &P of &N";Expect(11);
            doc.RemovePersonalInformation=true;Expect(17);
            Margins(Sheet("Tracker").PageSetup,54,18);Expect(22);
        }
    }
}
