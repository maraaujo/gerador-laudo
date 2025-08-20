using System;
using System.Collections.Generic;
using System.IO;
using System.Linq; // <- necessário para OrderBy

class Program
{
    static void Main()
    {
        string templatePath = @"C:\Users\mclem\Downloads\MACHO_CASTRADO.docx";
        string pasta = @"D:\Projetos\Pacientes\Luna_Canina_4_PastorAlemao_Maria_CVAS_19-08-2015";
        string nomePasta = Path.GetFileName(pasta);

        string[] dados = nomePasta.Split('_');
        string nomeAnimal = dados.Length > 0 ? dados[0] : "";
        string especie = dados.Length > 1 ? dados[1] : "";
        string idade = dados.Length > 2 ? dados[2] : "";
        string raca = dados.Length > 3 ? dados[3] : "";
        string nomeTutor = dados.Length > 4 ? dados[4] : "";
        string clinica = dados.Length > 5 ? dados[5] : "";
        string dataNascimento = dados.Length > 6 ? dados[6] : "";
        string local = "Brasília-DF";

        var map = new Dictionary<string, string>
        {
            { "{NomeAnimal}",     nomeAnimal },
            { "{Especie}",        especie },
            { "{Idade}",          idade },
            { "{Raca}",           raca },
            { "{Tutor}",          nomeTutor },
            { "{Clinica}",        clinica },
            { "{Local}",          local },
            { "{DataNascimento}", dataNascimento }
        };

        string outputPath = Path.Combine(pasta, "Relatorio_Preenchido.docx");

        // 1) Preenche textos no template -> outputPath
        DocxTemplateFiller.Preencher(templatePath, outputPath, map);

        // 2) Mapeia as imagens {Imagem1},{Imagem2},... e INSERE
        var imagens = Directory.GetFiles(pasta, "*.jpg")
                               .OrderBy(f => f)
                               .ToList();

        var mapImgs = new Dictionary<string, string>();
        for (int i = 0; i < imagens.Count && i < 5; i++)
            mapImgs[$"{{Imagem{i + 1}}}"] = imagens[i];

  
        Console.WriteLine("Gerado em: " + outputPath);
    }
}
