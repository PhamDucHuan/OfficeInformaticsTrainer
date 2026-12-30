using MosTrainer.Grading;

internal sealed partial class Extended
{
    dynamic Find(string text,int occurrence=1)
    {
        dynamic range=doc.Content;
        for(int i=0;i<occurrence;i++)
        {
            if(i>0)range=doc.Range(range.End,doc.Content.End);
            if(!range.Find.Execute(FindText:text,Forward:true,Wrap:0,MatchCase:false,MatchWholeWord:false,MatchWildcards:false))
                throw new InvalidOperationException("Missing text "+text);
        }
        return range;
    }
    dynamic After(string text,int occurrence=1)
    {
        dynamic range=Find(text,occurrence);
        range.Collapse(0);
        return range;
    }
    dynamic End()=>doc.Range(doc.Content.End-1,doc.Content.End-1);
    string Resource(string name)=>Directory.EnumerateFiles(Path.GetDirectoryName(exam.TemplatePath),name,SearchOption.AllDirectories).First();
    void AddFile(string name,string heading,int occurrence=1)
    {
        dynamic p=Find(heading,occurrence).Paragraphs[1].Range;
        doc.Range(p.End,p.End).InsertFile(Resource(name));
    }
    void Tabs(string[] keys,params (float pos,int type,int leader)[] stops)
    {
        foreach(string text in keys)
        {
            dynamic tabs=Find(text).ParagraphFormat.TabStops;
            tabs.ClearAll();
            foreach(var item in stops)tabs.Add(item.pos,item.type,item.leader);
        }
    }
    dynamic Photo(int x,int y,float width=120,float height=80)=>doc.Shapes.AddPicture(Picture(),false,true,x,y,width,height,doc.Range(0,0));
    dynamic BoxWord(string text,int top)
    {
        dynamic shape=doc.Shapes.AddTextbox(1,12,top,320,72,doc.Range(0,0));
        shape.TextFrame.TextRange.Text=text;
        return shape;
    }
    void EndNotes()
    {
        string name="Tổ chức Giáo dục, Khoa học và Văn hóa Liên Hiệp Quốc";
        if(N==46)Find("Tố chức Giáo dục, Khoa học và Văn hóa Liên Hiệp Quốc").Delete();
        doc.Endnotes.Add(After("UNESCO"),Text:name);
        if(N==46)Expect(2);
        doc.Endnotes.Add(After("HSBC"),Text:"Tập đoàn tài chính HSBC");
        doc.Endnotes.Add(After("FIFA"),Text:"Liên đoàn bóng đá thế giới");
        doc.Endnotes.Add(After("UEFA"),Text:"Liên đoàn bóng đá châu Âu");
        int q=N==46?3:N==47?2:5;
        Expect(q);
        doc.Endnotes[4].Range.Text="Sai";
        Expect(q,false);
        if(N==46)
        {
            doc.Endnotes.NumberStyle=3;
            doc.Endnotes.StartingNumber=3;
            Expect(5);
        }
    }
    void EarthNotes()
    {
        if(N==47)
        {
            doc.Footnotes.Add(After("CO2"),Text:"Khí Carbon dioxide");
            doc.Footnotes.Add(After("MW"),Text:"Megawatt");
        }
        const string greenhouse="Hiện tượng nghẽn nhiệt trong bầu khí quyển của Trái Đất";
        doc.Footnotes.Add(After("El Niño"),Text:"Hiện tượng nước biển nóng lên");
        if(N==46)
        {
            dynamic wrong=doc.Footnotes.Add(After("Hiệu ứng nhà kính"),Text:greenhouse);
            Expect(1,false);
            wrong.Delete();
        }
        doc.Footnotes.Add(After("Hiệu ứng nhà kính",2),Text:greenhouse);
        if(N==46)
        {
            Expect(1);
            doc.Footnotes[1].Delete();
            Expect(4);
            doc.Footnotes[1].Range.Text="Sai";
            Expect(1,false);
        }
        EndNotes();
    }
    void Toc(int q,string title,int depth)
    {
        var r=Find(title).Paragraphs[1].Range;
        dynamic table=doc.TablesOfContents.Add(doc.Range(r.End,r.End),true,1,depth);
        Expect(q);
        table.Delete();
        Expect(q,false);
    }
    void CheckSample(string name,params int[] questions)
    {
        string file=FileInCopy("sample.docx");
        File.Copy(Resource(name),file);
        dynamic result=doc.Application.Documents.Open(file,ReadOnly:true,AddToRecentFiles:false);
        try
        {
            foreach(int q in questions)
            {
                var grade=Grader.CheckQuestion(q-1,exam.Tasks[q-1],(object)result);
                Count++;
                if(grade.Passed==true) record(q,true);
                test($"SAMPLE {N}.{q} {grade.Message}",grade.Passed==true);
            }
        }
        finally{result.Close(0);}
    }
    void SaveDocument(int q,string name)
    {
        string output=FileInCopy(name);
        doc.SaveAs2(output,16,AddToRecentFiles:false);
        Expect(q);
    }
    void Word()
    {
        string[] phones={"1900 1870","1900 2045","27308668"};
        switch(N)
        {
            case 1:
                foreach(int q in new[]{1,2})
                {
                    string name=q==1?"Baitho.docx":"ThoThuphap.docx";
                    string[] verse=exam.Tasks[q-1].Text.Split('\n').TakeLast(4).ToArray();
                    doc.Content.Text=string.Join("\r",verse);
                    doc.Content.Font.Name=q==1?"VNI-Script":".VNTime";
                    doc.Content.Font.Size=q==1?32:18;
                    SaveDocument(q,name);
                    doc.Paragraphs[4].Range.Text="Sai";
                    doc.Save();
                    Expect(q,false);
                }
                break;
            case 2:
            case 3:
                AddFile("History.docx",N==2?"Giới thiệu iPhone":"Lịch sử ra đời iPhone",N==2?2:1);
                Expect(N==2?3:4);
                Find("Steve Jobs").Delete();
                Expect(N==2?3:4,false);
                break;
            case 4:
                AddFile("Gioithieu.docx","Giới thiệu về trường",2);
                Expect(4,false);
                After("TDTU").InsertAfter("®");
                Expect(4);
                break;
            case 5:
                AddFile("HinhAnh.docx","Một số hình ảnh về trường",2);
                Expect(4);
                break;
            case 6:
            case 7:
            case 10:
                Try("watermark",()=>{
                    int q=N==6?7:N==7?11:9;
                    dynamic image=doc.Sections[1].Headers[1].Shapes.AddTextEffect(0,N==10?"Du Lịch":"Xách balo lên và đi",
                        N==6?"Cambria":"Times New Roman",54,0,0,50,100);
                    image.Fill.ForeColor.RGB=192;
                    image.Rotation=N==7?0:315;
                    Expect(q);
                    image.Rotation=90;
                    Expect(q,false);
                });
                break;
            case 11:
                CheckSample("Data1_Tuan4_Result.docx",2,4);
                dynamic title=Find("Du lịch Đà Lạt");
                title.Font.Spacing=8;
                Expect(7);title.Font.Spacing=7;Expect(7,false);
                End().InsertAfter("\r");
                End().InsertFile(Resource("Tours.docx"));
                Expect(9);
                break;
            case 14:
                CheckSample("Data1_Tuan4_Output.docx",1,2,4,5,6);
                dynamic head=Find("Biên bản ghi nhớ");
                head.Case=1;
                head.Font.Name="Times New Roman";head.Font.Size=30;
                head.Font.Color=255;head.Font.Bold=-1;head.ParagraphFormat.Alignment=1;
                Expect(3);head.Font.Bold=0;Expect(3,false);
                doc.Content.Find.Execute(FindText:"kinh doanh",ReplaceWith:"buôn bán",Replace:2);
                Expect(19);
                Find("tăng cường năng lực").Paragraphs[1].Range.Find.Execute(FindText:"buôn bán",ReplaceWith:"kinh doanh",Replace:2,Wrap:0);
                Expect(20);
                break;
            case 15:
                CheckSample("Data2_Tuan4_Output.docx",2,3,4,6);
                dynamic heading=doc.Styles[-3];
                heading.Font.Size=20;heading.Font.Color=8388608;
                heading.Font.Italic=-1;heading.Font.SmallCaps=-1;
                Expect(5);heading.Font.SmallCaps=0;Expect(5,false);
                break;
            case 16:
                Tabs(phones,(36,0,0),(108,0,0),(252,0,0));Expect(9);
                Tabs(phones,(36,0,0),(108,0,1),(252,0,1));Expect(10);
                Find(phones[2]).ParagraphFormat.TabStops.ClearAll();
                Expect(9,false);Expect(10,false);
                dynamic bullet=doc.Range(Find("Combo bao gồm").Start,Find("phòng gym").End);
                bullet.ListFormat.ApplyBulletDefault();
                bullet.ParagraphFormat.SpaceAfter=12;
                Expect(11);bullet.ParagraphFormat.SpaceAfter=6;Expect(11,false);
                dynamic numbers=doc.Range(Find("Vé máy bay khứ hồi chiều").Start,Find("bay cuối tuần").End);
                numbers.ListFormat.ApplyNumberDefault();
                numbers.ParagraphFormat.SpaceAfter=12;
                Expect(12);numbers.ParagraphFormat.SpaceAfter=6;Expect(12,false);
                break;
            case 17:
                Tabs(new[]{"Tới:","Tranthaihoa","Giamdoc","15/05/2017","Về:"},(108,0,0));
                Expect(2);
                Find("Về:").ParagraphFormat.TabStops.ClearAll();
                Expect(2,false);
                doc.Range(Find("Cả hai bên đồng ý").Start,Find("Thỏa thuận này được lập").End).ListFormat.ApplyNumberDefault();
                Expect(4);
                AddFile("San pham ben A.docx","Các sản phẩm bên A");
                Expect(5);
                break;
            case 18:
                Tabs(phones,(108,0,0),(180,0,1),(324,2,1));
                Expect(6);
                Tabs(phones,(180,0,1),(324,2,1));
                Expect(7);Expect(6,false);
                Find(phones[0]).ParagraphFormat.TabStops.ClearAll();
                Expect(7,false);
                break;
            case 20:
                Tabs(new[]{"Hoàng Phi","Lê Đăng Khoa","Huỳnh Văn Kha"},(180,1,1),(324,2,2));
                Expect(4);
                Find("Hoàng Phi").ParagraphFormat.TabStops.ClearAll();
                Expect(4,false);
                break;
            case 22:
            {
                dynamic a=Photo(20,50,194.4f,144), b=Photo(180,70);
                a.WrapFormat.Type=0;
                b.WrapFormat.Type=0;
                Expect(1);b.WrapFormat.Type=3;Expect(1,false);
                b.Delete();
                a.Title="LamVienSquare";Expect(5);a.Title="other";Expect(5,false);
                dynamic arrow=doc.Shapes.AddShape(33,10,120,200,40);
                Expect(7);
                arrow.AutoShapeType=51;
                arrow.TextFrame.TextRange.Text="NHẤC ALO LÊN VÀ ĐI";
                Expect(8);
                dynamic copy=arrow.Duplicate();
                copy.TextFrame.TextRange.Text="ĐẶT ONLINE GIẢM 5%";
                Expect(9);copy.TextFrame.TextRange.Text="Sai";Expect(9,false);
                break;
            }
            case 25:
                dynamic pic=Photo(10,22,288,180);
                pic.LockAspectRatio=-1;
                Expect(1);pic.LockAspectRatio=0;Expect(1,false);
                break;
            case 29:
                Photo(40,40);
                dynamic next=Photo(100,80);
                Expect(8);
                next.Left=275;Expect(8,false);
                BoxWord("ĐẶT NGAY 1900 1870",160);
                dynamic phone=BoxWord("TƯ VẤN THÊM 1900 2045",210);
                Expect(9);phone.TextFrame.TextRange.Text="Sai";Expect(9,false);
                break;
            case 30:
                Photo(15,15).WrapFormat.Type=0;
                Expect(1);
                BoxWord("Combo 3N2Đ 2.999 triệu/khách",100);
                Expect(2);
                BoxWord("Combo bao gồm",190);
                dynamic ticket=BoxWord("Vé máy bay khứ hồi",270);
                Expect(3);ticket.Delete();Expect(3,false);
                break;
            case 35:
                dynamic link=doc.Hyperlinks.Add(Find("2 bánh"),Address:"https://giaxe.2banh.vn",ScreenTip:"Bảng giá xe 2 bánh");
                Expect(11);link.ScreenTip="sai";Expect(11,false);
                break;
            case 37:
                Try("heading links",()=>{
                    foreach(string title in new[]{"Giới thiệu iPhone","Bảng giá iPhone chính hãng"})
                    {
                        string name=title.StartsWith("Giới")?"GioiThieu":"BangGia";
                        doc.Bookmarks.Add(name,Find(title,2));
                        doc.Hyperlinks.Add(Find(title),SubAddress:name);
                    }
                    Expect(12);
                    doc.Bookmarks["BangGia"].Delete();Expect(12,false);
                });
                Try("bookmark",()=>{
                    doc.Bookmarks.Add("iphonex",Find("iPhone X"));
                    Expect(11);
                    dynamic h=doc.Hyperlinks.Add(Find("iPhone thế hệ mới nhất – iPhone X"),SubAddress:"iphonex",ScreenTip:"Xem giá bán");
                    Expect(13);h.ScreenTip="Sai";Expect(13,false);
                });
                doc.Hyperlinks.Add(Photo(30,30),Address:"https://www.apple.com/iphone");
                Expect(14);
                break;
            case 38:
                dynamic first=doc.Tables[1];
                first.Rows[1].Range.ParagraphFormat.Alignment=1;
                Expect(3);first.Cell(1,2).Range.ParagraphFormat.Alignment=0;Expect(3,false);
                doc.Hyperlinks.Add(Find("www.vppdieptienhuy.com"),Address:"https://www.vppdieptienhuy.com",ScreenTip:"Bấm vào đây để liên kết đến Website",TextToDisplay:"Địa chỉ Website");
                Expect(9);
                doc.Hyperlinks.Add(Find("diepha@vppdieptienhuy.com"),Address:"mailto:diepha@vppdieptienhuy.com");
                Expect(10);
                End().InsertAfter("\rBảng 2\r");
                End().FormattedText=first.Range.FormattedText;
                Expect(6);
                doc.Tables[2].Cell(2,2).Range.Text="Sai";Expect(6,false);
                End().InsertAfter("\rBảng 3\r");
                doc.Bookmarks.Add("BangDGN",Find("Bảng 2"));
                doc.Bookmarks.Add("BangDGL",Find("Bảng 3"));
                Expect(11);doc.Bookmarks["BangDGL"].Delete();Expect(11,false);
                break;
            case 40:
                dynamic earth=doc.InlineShapes[1].ConvertToShape();
                earth.WrapFormat.Type=0;
                earth.RelativeHorizontalPosition=1;
                earth.Left=0;
                Expect(3);earth.Left=150;Expect(3,false);
                break;
            case 45:
                for(int i=0;i<4;i++)doc.InlineShapes.AddPicture(Picture(),false,true,End());
                Expect(4);
                break;
            case 46:
            case 47:
                Try("TOC",()=>Toc(N==46?6:1,"Mục lục",2));
                EarthNotes();
                break;
            case 48:EndNotes();break;
            case 49:
                doc.Footnotes.Add(After("DNN"),Text:"Deep Neural Network"); Expect(1);
                doc.Footnotes.Add(After("Hill"),Text:"Tên viết tắt của tác giả S. L. Hill");Expect(2);
                doc.Endnotes.Add(After("Học sâu"),Text:"Deep Learning");
                doc.Endnotes.NumberStyle=4;
                doc.Endnotes.StartingNumber=2;Expect(3);
                doc.Endnotes.StartingNumber=1;Expect(3,false);
                break;
            case 50:
                for(int i=1;i<=3;i++)
                {
                    dynamic style=doc.Styles.Add("Đề mục "+i,1);
                    int color=i==1?7:i==2?4:5;
                    foreach(dynamic p in doc.Paragraphs)
                    {
                        if(p.Range.End-p.Range.Start<2)continue;
                        if(p.Range.Characters[1].HighlightColorIndex==color)p.Range.Style=style;
                    }
                    Expect(i);
                }
                break;
            case 51:
                doc.Footnotes[1].Range.Text="Là một khái niệm trong lĩnh vực giáo dục";
                Expect(9);Expect(8,false);
                doc.Footnotes.Add(After("Đánh giá"),Text:"Là một khái niệm trong lĩnh vực giáo dục");
                Expect(8);
                doc.Endnotes.Add(After("Objective test)"),Text:"Cần xây dựng ngân hàng câu hỏi");Expect(10);
                break;
            case 56:
                doc.Footnotes.Add(After("About TDTU"),Text:"Ton Duc Thang University");Expect(3);
                Find("Insert Table of content here").Delete();
                Toc(2,"Table of contents",3);
                break;
        }
    }
}
