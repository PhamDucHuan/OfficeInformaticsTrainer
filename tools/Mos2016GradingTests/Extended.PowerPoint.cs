internal sealed partial class Extended
{
    dynamic Box(int slide,string value,int y=30)
    {
        dynamic box=doc.Slides[slide].Shapes.AddTextbox(1,10,y,580,35);
        box.TextFrame.TextRange.Text=value;
        return box;
    }
    void PowerPoint()
    {
        while(doc.Slides.Count>0)doc.Slides[1].Delete();
        for(int i=1;i<=(N==1?8:N==2?6:25);i++)doc.Slides.Add(i,N==3?2:12);
        switch(N)
        {
            case 1:
                Try("master",()=>{
                    dynamic title=doc.SlideMaster.Shapes.Title;
                    dynamic font=title.TextFrame.TextRange.Font;
                    font.Name="Arial";font.Size=44;font.Bold=-1;
                    title.Line.Visible=-1;
                    Expect(2); font.Size=43;Expect(2,false);
                });
                Try("navigation",()=>{
                    int i=3;
                    foreach(string label in new[]{"Hình ảnh","Biểu đồ","Chia cột","Chèn bảng","Video","WordArt"})
                    {
                        dynamic click=Box(2,label,i*40).TextFrame.TextRange.ActionSettings[1];
                        click.Action=7;
                        click.Hyperlink.SubAddress=$"{doc.Slides[i].SlideID},{i},Slide {i}";
                        i++;
                    }
                    Expect(5,false);
                    Box(2,"Kết thúc",380).ActionSettings[1].Action=6;
                    Expect(5);
                });
                Try("all slides",()=>{
                    for(int i=1;i<=8;i++)
                    {
                        dynamic s=doc.Slides[i];
                        s.FollowMasterBackground=0;
                        s.Background.Fill.Solid();
                        s.Background.Fill.ForeColor.RGB=0x221100;
                        s.SlideShowTransition.EntryEffect=1793;
                        if(i==1)continue;
                        for(int action=1;action<=5;action++)
                            s.Shapes.AddShape(1,action*40,430,30,30).ActionSettings[1].Action=action;
                        dynamic f=s.HeadersFooters;
                        f.SlideNumber.Visible=-1;
                        f.DateAndTime.Visible=-1;
                        f.DateAndTime.UseFormat=0;
                        f.DateAndTime.Text="30/12/2026";
                        f.Footer.Visible=-1;
                        f.Footer.Text="Nguyễn Anh";
                    }
                    Expect(3);Expect(4);Expect(6);Expect(7);
                    doc.Slides[8].HeadersFooters.Footer.Visible=0;
                    doc.Slides[8].Background.Fill.ForeColor.RGB=16777215;
                    doc.Slides[8].Shapes[1].ActionSettings[1].Action=0;
                    doc.Slides[8].SlideShowTransition.EntryEffect=0;
                    Expect(3,false);Expect(4,false);Expect(6,false);Expect(7,false);
                });
                break;
            case 2:
                Box(1,"Trắc nghiệm Windows");
                Box(2,"Câu 1. Bộ nhớ. Đúng / Sai");
                Box(3,"Câu 2. Control Panel. Đúng / Sai");
                Box(4,"Ctrl - Cut / Copy / Paste / Delete");
                Box(5,"Câu 10. Phát biểu về máy tính");
                Expect(1,false);
                Box(6,"Câu 11. Windows Explorer - Thanh tiêu đề");
                Expect(1);
                int index=0;
                foreach(int seconds in new[]{5,9,15,41,38,19})
                {
                    dynamic advance=doc.Slides[++index].SlideShowTransition;
                    advance.AdvanceOnTime=-1;
                    advance.AdvanceTime=seconds;
                }
                Expect(2);doc.Slides[6].SlideShowTransition.AdvanceTime=18;Expect(2,false);
                doc.SaveCopyAs(FileInCopy("Practice.ppsx"),28);
                Expect(3);
                doc.PrintOptions.OutputType=8;
                void Export(int output)
                {
                    dynamic pages=doc.PrintOptions.Ranges.Add(1,6);
                    doc.ExportAsFixedFormat(FileInCopy("Handout.pdf"),2,1,0,1,output,0,pages,1);
                }
                Export(8);
                Expect(4);
                Export(1);
                Expect(4,false);
                break;
            case 3:
                Try("media",()=>{
                    string root=Path.GetDirectoryName(exam.TemplatePath);
                    string Media(string file)=>Directory.EnumerateFiles(root,file,SearchOption.AllDirectories).First();
                    dynamic sound=doc.Slides[1].Shapes.AddMediaObject2(Media("Audio.mp3"),0,-1,20,20);
                    Expect(8); Expect(9,false);
                    sound.AnimationSettings.PlaySettings.PlayOnEntry=-1;
                    sound.AnimationSettings.PlaySettings.HideWhileNotPlaying=-1;
                    Expect(9);
                    dynamic movie=doc.Slides[25].Shapes.AddMediaObject2(Media("20thTDT.wmv"),0,-1,10,30,240,150);
                    movie.AnimationSettings.PlaySettings.PlayOnEntry=0;
                    Expect(11); Expect(12,false);
                    movie.AnimationSettings.PlaySettings.PlayOnEntry=-1;
                    Expect(12);movie.Left=doc.PageSetup.SlideWidth-240;Expect(11,false);
                });
                Try("layouts",()=>{
                    Expect(7);doc.Slides[22].Layout=12;Expect(7,false);
                    Expect(10,false);
                    doc.Slides[25].Layout=34;
                    Expect(10);
                    dynamic layout=doc.Slides[1].CustomLayout;
                    layout.FollowMasterBackground=0;
                    layout.Background.Fill.PresetTextured(5);
                    layout.Background.Fill.PresetTextured(6);
                    Expect(4,false);
                    layout.Background.Fill.PresetTextured(5);
                    Expect(4);layout.Background.Fill.Solid();Expect(4,false);
                    foreach(dynamic shape in layout.Shapes.Placeholders)
                        if(shape.PlaceholderFormat.Type==15)shape.TextFrame.TextRange.Text="Trung Tâm Tin Học";
                    Expect(5);
                    dynamic btn=layout.Shapes.AddShape(1,10,doc.PageSetup.SlideHeight-55,35,35);
                    btn.ActionSettings[1].Action=2;
                    Expect(16,false);
                    layout.Shapes.AddShape(1,doc.PageSetup.SlideWidth-55,doc.PageSetup.SlideHeight-55,35,35).ActionSettings[1].Action=1;
                    Expect(16);
                    dynamic effect=layout.TimeLine.MainSequence.AddEffect(layout.Shapes.Placeholders[2],1);
                    Expect(13);effect.Exit=-1;Expect(13,false);
                });
                Try("bevel",()=>{
                    void Style(dynamic shape)
                    {
                        dynamic font=shape.TextFrame2.TextRange.Font;
                        font.Fill.ForeColor.ObjectThemeColor=8;
                        shape.TextFrame2.ThreeD.BevelTopType=2;
                    }
                    Style(doc.SlideMaster.Shapes.Title);
                    foreach(dynamic l in doc.SlideMaster.CustomLayouts)if(l.Shapes.HasTitle!=0)Style(l.Shapes.Title);
                    Expect(3);
                    doc.Slides[1].CustomLayout.Shapes.Title.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor=5;
                    Expect(3,false);
                });
                dynamic link=Box(1,"Trường ĐH Tôn Đức Thắng").TextFrame.TextRange.ActionSettings[1];
                link.Action=7;
                link.Hyperlink.Address="https://cait.tdtu.edu.vn";
                Expect(18);link.Hyperlink.Address="https://example.org";Expect(18,false);
                string studentFolder = Directory.CreateDirectory(FileInCopy("T2_NguyenVanAn_123456")).FullName;
                string pdf = Path.Combine(studentFolder, "MyPDF.pdf");
                doc.SaveCopyAs(pdf,32);
                Expect(21);
                File.Move(pdf, FileInCopy("MyPDF.pdf"));
                Expect(21,false);
                break;
        }
    }
}
