namespace LeitorWord
{
    internal class Program
    {
        static void Main(string[] args)
        {
            var wordService = new WordService();
            var printService = new PrintService();

            string template = @"C:\Braz-Tesol\Templates-Etiqueta\Modelo.docx";
            string dataFormatada = DateTime.Now.ToString("yyyy-MM-dd_HHhmm");
            string destino = @$"C:\Braz-Tesol\Templates-Etiqueta\Resultado-{dataFormatada}.docx";

            var dadosEtiqueta = new
            {
                Nome = "James",
                Sobrenome = "Santos",
                Empresa = "BRAZ-TESOL"
            };

            // Bloco 1: Gera o Word corrigindo os bugs de layout que resolvemos antes
            wordService.GerarDocumento(template, destino, dadosEtiqueta);

            // Bloco 2: Copie o nome exato da impressora deles no Windows e manda bala!
            string nomeImpressoraDeles = "Zebra GC420t";
            printService.ImprimirViaOnlyOffice(destino, nomeImpressoraDeles);
        }
    }
}
