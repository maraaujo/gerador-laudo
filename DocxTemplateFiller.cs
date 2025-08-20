using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;

class DocxTemplateFiller
{
    
    private static void ReplaceInPart(OpenXmlPart part, IDictionary<string, string> map)
    {
       
        string xml;
        using (var sr = new StreamReader(part.GetStream(FileMode.Open, FileAccess.Read), Encoding.UTF8, true, 1024, leaveOpen: false))
            xml = sr.ReadToEnd();

       
        foreach (var kv in map)
        {
           
            var escaped = SecurityElementEscape(kv.Value ?? "");
            xml = xml.Replace(kv.Key, escaped);
        }

        using var ms = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(ms); 
    }

    private static string SecurityElementEscape(string s)
    {
        if (string.IsNullOrEmpty(s)) return string.Empty;
        return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
    }

    public static void Preencher(string templatePath, string outputPath, IDictionary<string, string> map)
    {
        File.Copy(templatePath, outputPath, overwrite: true);

        using var doc = WordprocessingDocument.Open(outputPath, true);


        if (doc.MainDocumentPart != null)
            ReplaceInPart(doc.MainDocumentPart, map);

        if (doc.MainDocumentPart != null)
        {
            foreach (var header in doc.MainDocumentPart.HeaderParts)
                ReplaceInPart(header, map);

            // Rodapés
            foreach (var footer in doc.MainDocumentPart.FooterParts)
                ReplaceInPart(footer, map);
        }
    }
}
