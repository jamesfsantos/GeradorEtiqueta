using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.IO;
using System.Linq;

namespace LeitorWord
{
    public class WordService
    {
        public void GerarDocumento(string template, string destino, object dados)
        {
            File.Copy(template, destino, true);

            using var doc = WordprocessingDocument.Open(destino, true);
            var paragrafos = doc.MainDocumentPart.Document.Descendants<Paragraph>().ToList();
            var propriedades = dados.GetType().GetProperties();

            // Guardamos os valores para o ajuste de espaçamento no final
            string valorNome = dados.GetType().GetProperty("Nome")?.GetValue(dados)?.ToString() ?? "";
            string valorSobrenome = dados.GetType().GetProperty("Sobrenome")?.GetValue(dados)?.ToString() ?? "";

            foreach (var paragrafo in paragrafos)
            {
                foreach (var prop in propriedades)
                {
                    string marcador = $"{{{{{prop.Name}}}}}";
                    string valor = prop.GetValue(dados)?.ToString() ?? "";

                    if (paragrafo.InnerText.Contains(marcador))
                    {
                        var runs = paragrafo.Descendants<Run>().ToList();
                        bool substituido = false;

                        for (int i = 0; i < runs.Count; i++)
                        {
                            var textElemento = runs[i].GetFirstChild<Text>();
                            if (textElemento == null) continue;

                            if (textElemento.Text.Contains(marcador))
                            {
                                textElemento.Text = textElemento.Text.Replace(marcador, valor);
                                textElemento.Space = SpaceProcessingModeValues.Preserve;
                                substituido = true;
                                break;
                            }

                            string acumulado = textElemento.Text;
                            int j = i + 1;

                            while (j < runs.Count && !acumulado.Contains(marcador) && marcador.StartsWith(acumulado))
                            {
                                var proximoText = runs[j].GetFirstChild<Text>();
                                if (proximoText != null)
                                {
                                    acumulado += proximoText.Text;
                                }
                                j++;
                            }

                            if (acumulado.Contains(marcador))
                            {
                                string stringModificada = acumulado.Replace(marcador, valor);
                                textElemento.Text = stringModificada;
                                textElemento.Space = SpaceProcessingModeValues.Preserve;

                                for (int k = i + 1; k < j; k++)
                                {
                                    var textParaLimpar = runs[k].GetFirstChild<Text>();
                                    if (textParaLimpar != null)
                                    {
                                        textParaLimpar.Text = string.Empty;
                                    }
                                }

                                substituido = true;
                                break;
                            }
                        }

                        if (substituido) continue;
                    }
                }

                // CORREÇÃO CIRÚRGICA: Força o espaço se o Nome e Sobrenome estiverem colados
                if (!string.IsNullOrEmpty(valorNome) && !string.IsNullOrEmpty(valorSobrenome))
                {
                    ForcarEspacoEntreNomeESobrenome(paragrafo, valorNome, valorSobrenome);
                }
            }

            doc.MainDocumentPart.Document.Save();
            Console.WriteLine("Documento gerado com sucesso com o espaçamento corrigido!");
        }

        private void ForcarEspacoEntreNomeESobrenome(Paragraph paragrafo, string nome, string sobrenome)
        {
            var runs = paragrafo.Descendants<Run>().ToList();

            for (int i = 0; i < runs.Count; i++)
            {
                var tAtual = runs[i].GetFirstChild<Text>();
                if (tAtual == null || string.IsNullOrEmpty(tAtual.Text)) continue;

                // 1. Localiza onde está o Nome gigante
                if (tAtual.Text.Contains(nome))
                {
                    for (int j = i + 1; j < runs.Count; j++)
                    {
                        var tProximo = runs[j].GetFirstChild<Text>();
                        if (tProximo == null || string.IsNullOrEmpty(tProximo.Text)) continue;

                        // 2. Localiza onde está o Sobrenome
                        if (tProximo.Text.Contains(sobrenome))
                        {
                            // Se o sobrenome foi parar no mesmo Run do nome ou herdou o estilo por erro do Word
                            // Vamos garantir a separação cirúrgica:

                            // Remove o sobrenome do bloco do Nome (caso esteja misturado)
                            if (tAtual.Text.Contains(sobrenome))
                            {
                                tAtual.Text = tAtual.Text.Replace(sobrenome, "").TrimEnd();
                            }

                            // Garante que o bloco do Nome Termina exatamente na última letra do nome
                            tAtual.Space = SpaceProcessingModeValues.Preserve;

                            // 3. Remove os estilos visuais do bloco do Sobrenome (tira o Negrito e o Tamanho 20)
                            if (runs[j].RunProperties != null)
                            {
                                // Remove o Negrito e esquece o tamanho gigante do template
                                runs[j].RunProperties.Bold = null;
                                runs[j].RunProperties.FontSize = null;

                                // Se houver estilos complexos de fonte herdados do Nome, nós resetamos o container
                                runs[j].RunProperties.RemoveAllChildren();
                            }

                            // 4. Injeta o espaço + o sobrenome limpo no bloco com tamanho normal
                            tProximo.Space = SpaceProcessingModeValues.Preserve;
                            tProximo.Text = " " + sobrenome.Trim();

                            return; // Ajuste de layout concluído com sucesso!
                        }
                    }
                }
            }
        }
    }
}