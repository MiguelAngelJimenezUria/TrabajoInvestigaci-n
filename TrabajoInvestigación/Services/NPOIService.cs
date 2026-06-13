namespace TrabajoInvestigación.Services;

using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

public class NpoiService
{
    public string CrearExcelSimple(string? nombreArchivo = null)
    {
        var carpetaExcels = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "TrabajoInvestigacion",
            "DocumentosNpoi");

        Directory.CreateDirectory(carpetaExcels);

        var nombreFinal = string.IsNullOrWhiteSpace(nombreArchivo)
            ? $"npoi_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            : $"{LimpiarNombreArchivo(nombreArchivo)}.xlsx";

        var rutaArchivo = Path.Combine(carpetaExcels, nombreFinal);

        IWorkbook workbook = new XSSFWorkbook();
        var hoja = workbook.CreateSheet("Demo");

        var filaEncabezado = hoja.CreateRow(0);
        filaEncabezado.CreateCell(0).SetCellValue("Campo");
        filaEncabezado.CreateCell(1).SetCellValue("Valor");

        var filaDatos = hoja.CreateRow(1);
        filaDatos.CreateCell(0).SetCellValue("Generado con NPOI");
        filaDatos.CreateCell(1).SetCellValue(DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"));

        hoja.AutoSizeColumn(0);
        hoja.AutoSizeColumn(1);

        using (var fs = new FileStream(rutaArchivo, FileMode.Create, FileAccess.Write))
        {
            workbook.Write(fs);
        }

        workbook.Close();
        return rutaArchivo;
    }

    private static string LimpiarNombreArchivo(string nombreArchivo)
    {
        var caracteresInvalidos = Path.GetInvalidFileNameChars();
        var nombreLimpio = new string(nombreArchivo
            .Where(c => !caracteresInvalidos.Contains(c))
            .ToArray())
            .Trim();

        return string.IsNullOrWhiteSpace(nombreLimpio) ? $"npoi_{DateTime.Now:yyyyMMdd_HHmmss}" : nombreLimpio;
    }
}