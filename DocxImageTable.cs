using System;
using System.Collections.Generic;
using System.Drawing; // requires System.Drawing.Common (Windows)
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

public  class DocxImageTable
{
    private const long EmusPerCm = 360000;

    public  void InserirTabelaDeImagensInPlace(
        string docxPath,
        IEnumerable<string> caminhosImagens,
        string placeholder = "{Galeria}",
        int colunas = 2,
        double larguraMaxPorImagemCm = 7.5,
        double alturaMaxPorImagemCm = 6.0,
        bool manterProporcao = true,
        bool bordasVisiveis = false)
    {
        using var doc = WordprocessingDocument.Open(docxPath, true);
        var main = doc.MainDocumentPart;

        var t = main.Document.Body.Descendants<Text>()
                 .FirstOrDefault(x => x.Text != null && x.Text.Contains(placeholder));

        Paragraph anchorPara;
        if (t != null)
        {
            t.Text = t.Text.Replace(placeholder, string.Empty);
            anchorPara = t.Ancestors<Paragraph>().FirstOrDefault()
                         ?? main.Document.Body.Elements<Paragraph>().LastOrDefault();
        }
        else
        {
           
            anchorPara = main.Document.Body.AppendChild(new Paragraph());
        }

        var table = CriarTabela(colunas, bordasVisiveis);

        var imgs = caminhosImagens.Where(File.Exists).ToList();
        for (int i = 0; i < imgs.Count; i++)
        {
            if (i % colunas == 0)
                table.AppendChild(new TableRow());

            var row = table.Elements<TableRow>().Last();
            var cell = new TableCell();
            row.AppendChild(cell);

            InserirImagemNaCelula(main, cell, imgs[i],
                                  larguraMaxPorImagemCm, alturaMaxPorImagemCm, manterProporcao);

            if (!cell.Elements<Paragraph>().Any())
                cell.AppendChild(new Paragraph());
        }

        // Completa a última linha com células vazias (opcional)
        var ultima = table.Elements<TableRow>().LastOrDefault();
        if (ultima != null)
        {
            int faltantes = colunas - ultima.Elements<TableCell>().Count();
            for (int k = 0; k < faltantes; k++)
                ultima.AppendChild(new TableCell(new Paragraph()));
        }

        // Insere a tabela logo após o parágrafo âncora
        anchorPara.InsertAfterSelf(table);

        main.Document.Save();
    }

    private Table CriarTabela(int colunas, bool bordasVisiveis)
    {
        var tbl = new Table();

        var props = new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" } // 100%
        );

        if (!bordasVisiveis)
        {
            props.Append(new TableBorders(
                new TopBorder { Val = BorderValues.None },
                new LeftBorder { Val = BorderValues.None },
                new BottomBorder { Val = BorderValues.None },
                new RightBorder { Val = BorderValues.None },
                new InsideHorizontalBorder { Val = BorderValues.None },
                new InsideVerticalBorder { Val = BorderValues.None }
            ));
        }

        tbl.AppendChild(props);
        tbl.Append(new TableGrid(Enumerable.Range(0, colunas).Select(_ => new GridColumn()).ToArray()));
        return tbl;
    }

    private void InserirImagemNaCelula(
        MainDocumentPart main,
        TableCell cell,
        string imagemPath,
        double larguraMaxCm,
        double alturaMaxCm,
        bool manterProporcao)
    {
        var p = new Paragraph(new Run());
        p.ParagraphProperties = new ParagraphProperties(
            new Justification { Val = JustificationValues.Center }
        );
        cell.AppendChild(p);

        // pega (ou cria) um Run para anexar o Drawing
        var r = p.GetFirstChild<Run>() ?? p.AppendChild(new Run());

        // tipo da imagem
        var partType = ObterTipoImagem(imagemPath);
        var imagePart = main.AddImagePart(partType);
        using (var fs = File.OpenRead(imagemPath))
            imagePart.FeedData(fs);

        // tamanho final em EMUs
        long cx, cy;
        if (manterProporcao)
        {
            using var bmp = new Bitmap(imagemPath);
            double alvoCx = larguraMaxCm * EmusPerCm;
            double alvoCy = alturaMaxCm * EmusPerCm;

            double ratioImg = (double)bmp.Width / bmp.Height;
            double ratioBox = larguraMaxCm / alturaMaxCm;

            if (ratioImg >= ratioBox) { cx = (long)alvoCx; cy = (long)(alvoCx / ratioImg); }
            else { cy = (long)alvoCy; cx = (long)(alvoCy * ratioImg); }
        }
        else
        {
            cx = (long)(larguraMaxCm * EmusPerCm);
            cy = (long)(alturaMaxCm * EmusPerCm);
        }

        var drawing = CriarDrawingInline(main.GetIdOfPart(imagePart), Path.GetFileName(imagemPath), cx, cy);
        r.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Drawing(drawing));
    }

    private ImagePartType ObterTipoImagem(string path)
    {
        var ext = (Path.GetExtension(path) ?? "").ToLowerInvariant();
        return ext switch
        {
            ".png" => ImagePartType.Png,
            ".gif" => ImagePartType.Gif,
            ".bmp" => ImagePartType.Bmp,
            ".tif" => ImagePartType.Tiff,
            ".tiff" => ImagePartType.Tiff,
            _ => ImagePartType.Jpeg,
        };
    }

    private DW.Inline CriarDrawingInline(string relId, string nome, long cx, long cy)
    {
        return new DW.Inline(
            new DW.Extent { Cx = cx, Cy = cy },
            new DW.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
            new DW.DocProperties { Id = 1U, Name = nome },
            new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(
                new A.GraphicData(
                    new PIC.Picture(
                        new PIC.NonVisualPictureProperties(
                            new PIC.NonVisualDrawingProperties { Id = 0U, Name = nome },
                            new PIC.NonVisualPictureDrawingProperties()
                        ),
                        new PIC.BlipFill(
                            new A.Blip { Embed = relId },
                            new A.Stretch(new A.FillRectangle())
                        ),
                        new PIC.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 0, Y = 0 },
                                new A.Extents { Cx = cx, Cy = cy }
                            ),
                            new A.PresetGeometry(new A.AdjustValueList())
                            { Preset = A.ShapeTypeValues.Rectangle }
                        )
                    )
                )
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
            )
        );
    }
}
