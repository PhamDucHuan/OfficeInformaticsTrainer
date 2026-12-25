from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'MosTrainer/Grading/WordCertificateChecks.cs';s=p.read_text('utf-8');start=s.index('        dynamic range =',s.index('private static CheckResult ClearFormat'));s=s[:start]+'''        var xml = System.Xml.Linq.XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        System.Xml.Linq.XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        var part = xml.Descendants(pkg + "part").Single(e => (string)e.Attribute(pkg + "name") == "/word/document.xml");
        var paragraphs = part.Descendants(w + "p").Where(p => string.Concat(p.Descendants(w + "t").Select(t => t.Value)).Trim() == a.Str("text")).ToList();
        if (paragraphs.Count != 1) return CheckResult.Fail("Không tìm thấy duy nhất cụm awarded to trong thân tài liệu.");
        var allowed = new[] { "lang", "noProof" };
        foreach (var run in paragraphs[0].Descendants(w + "r").Where(run => run.Descendants(w + "t").Any()))
            if (run.Element(w + "rPr")?.Elements().Any(e => !allowed.Contains(e.Name.LocalName)) == true)
                return CheckResult.Fail("awarded to vẫn còn định dạng riêng. Chọn cụm từ → Home → Clear All Formatting.");
        return CheckResult.Ok();
    }
}
''';p.write_text(s,'utf-8')
p=r/'tools/CertificateTests/Program.cs';s=p.read_text('utf-8');s=s.replace('Console.WriteLine("BEFOREXML="+doc.WordOpenXML);','').replace('Console.WriteLine("AFTERXML="+doc.WordOpenXML);','').replace('r.Font.Color=65280;','r=Find(doc,"awarded to");r.Font.Color=65280;');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8').replace('        if (_exportFolder.Visible) _text.Text +=', '        if (_exportFolder.Visible) { try { Directory.CreateDirectory(ExportFolderSettings.Folder); } catch (IOException) { } catch (UnauthorizedAccessException) { } }\n        if (_exportFolder.Visible) _text.Text +=');p.write_text(s,'utf-8')
p=r/'MosTrainer/Exams/mos-2019/word/practice/project-06/exam.json';import json;e=json.loads(p.read_text('utf-8-sig'));e['description']='Word 2019. Project 6 – Certificate. 8 câu có chấm tự động; thư mục lưu Cert.dotx mặc định Documents\\MOSTrainer và có thể đổi đường dẫn trong câu 8.';p.write_text(json.dumps(e,ensure_ascii=False,indent=2)+'\n','utf-8')
