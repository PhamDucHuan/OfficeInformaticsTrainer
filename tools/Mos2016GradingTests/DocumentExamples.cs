using MosTrainer.Grading;

internal sealed partial class Extended
{
    void WordOutputs()
    {
        for(int q=1;q<=exam.Tasks.Count;q++)
        {
            var checks=exam.Tasks[q-1].Checks;
            if(checks.Count!=1)continue;
            var c=new CheckArgs(checks[0]);
            if(c.Type!="2016.file" || c.Has("image"))continue;
            string name=c.Str("name");
            if(name.Contains("*"))continue;
            string full=FileInCopy(name);
            if(File.Exists(full))continue;
            File.WriteAllText(full,"Not an Office document");
            Expect(q,false);
            File.Delete(full);
            switch(Path.GetExtension(name).ToLowerInvariant())
            {
                case ".docx":doc.SaveAs2(full,16,AddToRecentFiles:false); break;
                case ".doc":doc.SaveAs2(full,0,AddToRecentFiles:false);break;
                case ".pdf":doc.ExportAsFixedFormat(full,17);break;
                case ".xps":doc.ExportAsFixedFormat(full,18);break;
                default:continue;
            }
            Expect(q);
        }
    }

    void DocumentExamples()
    {
        if(N is 2 or 3 or 4 or 5)
        {
            if(N==2 || N==3)
            {
                After("iPhone").InsertAfter("™");
                Expect(N==2?4:5);
                if(N==2){doc.Range(0,0).InsertBefore("©");Expect(5);}
            }
            if(N is 3 or 5)
            {
                doc.BuiltInDocumentProperties["Title"].Value=N==3?"iPhone":"Đại học Tôn Đức Thắng";
                Expect(10);
                doc.BuiltInDocumentProperties["Title"].Value="Sai";
                Expect(10,false);
            }
            doc.RemovePersonalInformation=true;Expect(9);
            doc.RemovePersonalInformation=false;Expect(9,false);
        }
        if(N is 6 or 7 or 9 or 10)
        {
            dynamic page=doc.Sections[1].PageSetup;
            page.Orientation=1;
            page.PaperSize=7;
            page.TopMargin=N is 6 or 9?72:36;
            page.BottomMargin=page.TopMargin;
            page.LeftMargin=N==6?144:36;
            page.RightMargin=page.LeftMargin;
            if(N==6)
            {
                Expect(2);
                page.TopMargin=36;page.BottomMargin=36;
                page.LeftMargin=36;page.RightMargin=36;
                Expect(3);Expect(2,false);
            }
            else
            {
                if(N==9)Expect(1);
                if(N==7)Expect(2);
                Expect(N==9?2:3);Expect(N==9?3:4);
                page.LeftMargin=65;
                Expect(N==9?2:3,false);
            }
        }
        if(N is 6 or 11 or 12 or 16 or 29)
        {
            dynamic title=Find("Du lịch Đà Lạt");
            title.Style=-2;
            foreach(string text in new[]{"Combo 3N2Đ","HOẶC nâng cấp","Điều kiện sử dụng","Hướng dẫn cách đặt"})
                Find(text).Style=-3;
            int question=N is 12 or 29?2:1;
            Expect(question);
            Find("HOẶC nâng cấp").Style=-1;
            Expect(question,false);
            if(N==12)
            {
                title.Font.Spacing=16.5;
                Expect(8);
                Find("Hướng dẫn cách đặt khuyến mãi này").Font.Spacing=-1;
                Expect(7);
            }
        }
        if(N==16)
        {
            dynamic first=Find("Với mức giá").ParagraphFormat;
            first.LineSpacingRule=1;Expect(5);
            Find("Bên cạnh").ParagraphFormat.KeepTogether=-1;Expect(6);
            Find("Lưu trú tại").ParagraphFormat.KeepWithNext=-1;Expect(7);
            first.LeftIndent=36;first.RightIndent=36;first.FirstLineIndent=36;Expect(8);
        }
        if(N==18)
        {
            doc.Content.ParagraphFormat.SpaceAfter=12;
            Expect(1);
            doc.Content.ParagraphFormat.LineSpacingRule=5;
            doc.Content.ParagraphFormat.LineSpacing=14.4;
            Expect(2);
            Find("Bên cạnh").ParagraphFormat.KeepTogether=-1;
            Find("Lưu trú tại").ParagraphFormat.KeepTogether=-1;
            Expect(3);
            Find("Lưu trú tại").ParagraphFormat.KeepWithNext=-1;Expect(4);
            for(int i=2;i<=3;i++)
            {
                dynamic fmt=doc.Paragraphs[i].Format;
                fmt.LeftIndent=72;fmt.RightIndent=72;fmt.FirstLineIndent=36;
                Expect(5,i==3);
            }
        }
        if(N is 35 or 36)
        {
            if(N==35)
            {
                dynamic table=doc.Tables[1];
                table.TopPadding=2.88;table.BottomPadding=2.88;table.LeftPadding=5.04;table.RightPadding=5.04;
                Expect(2);
                table.Rows[1].HeadingFormat=-1;Expect(4);
            }
            else
            {
                dynamic table=doc.Tables[1];
                for(int row=3;row<=39;row++)
                {
                    if(row is 10 or 18 or 24 or 34)continue;
                    foreach(int col in new[]{2,3})
                    {
                        if(col==2 && (row==15 || row>=24 && row!=26))continue;
                        dynamic cell=table.Cell(row,col).Range;
                        cell.Text="\uf06c";
                        cell=table.Cell(row,col).Range;
                        cell.Font.Name="Wingdings";cell.Font.Size=10;cell.Font.Color=0xc07000;
                    }
                }
                Expect(6);
                table.Cell(3,3).Range.Font.Color=255;Expect(6,false);
            }
        }
        if(N==40)
        {
            doc.PageSetup.HeaderDistance=43.2;
            doc.PageSetup.FooterDistance=14.4;
            Expect(8);Expect(9);
        }
        if(N==48)
        {
            doc.Footnotes.NumberStyle=3;doc.Footnotes.StartingNumber=12;
            Expect(4);
            doc.Footnotes.StartingNumber=11;Expect(4,false);
        }
        if(N==56 || N==62)
        {
            doc.ShowSpellingErrors=false;
            doc.ShowGrammaticalErrors=false;
            Expect(N==56?4:1);Expect(N==56?5:2);
        }
    }
}
