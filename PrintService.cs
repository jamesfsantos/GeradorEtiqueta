using System;
using System.Diagnostics;
using System.IO;
using System.Drawing.Printing;

namespace LeitorWord
{
    public class PrintService
    {
        public void ImprimirViaOnlyOffice(string caminhoDocx, string nomeImpressora)
        {
            if (!File.Exists(caminhoDocx))
            {
                throw new FileNotFoundException("O arquivo DOCX não foi encontrado.", caminhoDocx);
            }

            // 1. Define o caminho do executável do OnlyOffice
            string caminhoOnlyOffice = @"C:\Program Files\ONLYOFFICE\DesktopEditors\DocumentEditor.exe";
            if (!File.Exists(caminhoOnlyOffice))
            {
                caminhoOnlyOffice = @"C:\Program Files (x86)\ONLYOFFICE\DesktopEditors\DocumentEditor.exe";
            }

            if (!File.Exists(caminhoOnlyOffice))
            {
                Console.WriteLine("Erro: OnlyOffice não encontrado nas pastas padrão.");
                return;
            }

            // Cria um caminho temporário para o PDF (ex: Resultado.pdf)
            string caminhoPdf = Path.ChangeExtension(caminhoDocx, ".pdf");

            try
            {
                Console.WriteLine("OnlyOffice convertendo etiqueta para PDF em segundo plano...");

                // Comando oficial do OnlyOffice para conversão silenciosa:
                // --all : Garante execução em lote
                // --to=pdf : Formato de saída
                // --from=docx : Formato de entrada
                string argumentosConversao = $"--all --to=pdf \"{caminhoDocx}\"";

                ProcessStartInfo startInfo = new ProcessStartInfo
                {
                    FileName = caminhoOnlyOffice,
                    Arguments = argumentosConversao,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                using (Process processo = Process.Start(startInfo))
                {
                    processo.WaitForExit(10000); // Aguarda até 10 segundos a conversão
                }

                // 2. Se o PDF foi gerado com sucesso, mandamos para a impressora de etiquetas
                if (File.Exists(caminhoPdf))
                {
                    Console.WriteLine($"Enviando PDF para a impressora: {nomeImpressora}...");

                    // Usa o próprio motor de impressão do Windows para despachar o PDF
                    using (PrintDocument printDoc = new PrintDocument())
                    {
                        printDoc.PrinterSettings.PrinterName = nomeImpressora;

                        // Define o evento de renderização do arquivo
                        printDoc.PrintPage += (sender, e) =>
                        {
                            using (var imagem = System.Drawing.Image.FromFile(caminhoPdf))
                            {
                                // Desenha o PDF perfeitamente ajustado ao tamanho da etiqueta
                                e.Graphics.DrawImage(imagem, e.PageBounds);
                            }
                        };

                        printDoc.Print();
                    }

                    Console.WriteLine("Etiqueta impressa com sucesso!");

                    // Deleta o PDF temporário para não entulhar o PC do cliente
                    File.Delete(caminhoPdf);
                }
                else
                {
                    Console.WriteLine("Erro: O OnlyOffice não conseguiu gerar o PDF temporário.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erro no processo de impressão: {ex.Message}");
            }
        }
    }
}