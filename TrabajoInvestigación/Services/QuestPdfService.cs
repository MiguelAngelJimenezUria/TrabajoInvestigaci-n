namespace TrabajoInvestigación.Services;

using QuestPDF.Fluent;
using QuestPDF.Helpers;

public class QuestPdfService
{
    public string CrearPdfSimple(string? nombreArchivo = null)
    {
        var carpetaPdfs = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "TrabajoInvestigacion",
            "DocumentosPdf");

        Directory.CreateDirectory(carpetaPdfs);

        var nombreFinal = string.IsNullOrWhiteSpace(nombreArchivo)
            ? $"pdf_{DateTime.Now:yyyyMMdd_HHmmss}.pdf"
            : $"{LimpiarNombreArchivo(nombreArchivo)}.pdf";

        var rutaArchivo = Path.Combine(carpetaPdfs, nombreFinal);

        Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Margin(40);
                page.Size(PageSizes.A4);

                page.Header()
                    .Text("Demostracion QuestPDF")
                    .SemiBold()
                    .FontSize(20)
                    .FontColor(Colors.Blue.Darken2);

                page.Content().Column(column =>
                {
                    column.Spacing(10);
                    column.Item().Text("Este es un PDF simple generado desde ASP.NET Core.");
                    column.Item().Text($"Fecha: {DateTime.Now:dd/MM/yyyy HH:mm:ss}");
                });

                page.Footer()
                    .AlignCenter()
                    .Text(text =>
                    {
                        text.Span("Pagina ");
                        text.CurrentPageNumber();
                    });
            });
        }).GeneratePdf(rutaArchivo);

        return rutaArchivo;
    }

    private static string LimpiarNombreArchivo(string nombreArchivo)
    {
        var caracteresInvalidos = Path.GetInvalidFileNameChars();
        var nombreLimpio = new string(nombreArchivo
            .Where(c => !caracteresInvalidos.Contains(c))
            .ToArray())
            .Trim();

        return string.IsNullOrWhiteSpace(nombreLimpio) ? $"pdf_{DateTime.Now:yyyyMMdd_HHmmss}" : nombreLimpio;
    }
}