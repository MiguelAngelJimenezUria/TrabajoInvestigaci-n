namespace TrabajoInvestigación.Services;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;

public class OpenXmlService
{
    public string CrearDocumentoSimple(string? nombreArchivo = null)
    {
        var carpetaDocumentos = ObtenerCarpeta("DocumentosWord");

        var nombreFinal = string.IsNullOrWhiteSpace(nombreArchivo)
            ? $"documento_{DateTime.Now:yyyyMMdd_HHmmss}.docx"
            : $"{LimpiarNombreArchivo(nombreArchivo)}.docx";

        var rutaArchivo = Path.Combine(carpetaDocumentos, nombreFinal);

        using (var documentoWord = WordprocessingDocument.Create(rutaArchivo, WordprocessingDocumentType.Document))
        {
            var partePrincipal = documentoWord.AddMainDocumentPart();
            partePrincipal.Document = new Document(
                new Body(
                    new Paragraph(
                        new ParagraphProperties(
                            new Justification { Val = JustificationValues.Center }),
                        new Run(
                            new RunProperties(new Bold(), new FontSize { Val = "32" }),
                            new Text("Documento generado con OpenXML"))),
                    new Paragraph(
                        new Run(
                            new Text($"Fecha: {DateTime.Now:dd/MM/yyyy HH:mm:ss}"))),
                    new Paragraph(
                        new Run(
                            new Text("Este archivo se creo localmente desde un endpoint en ASP.NET Core.")))));

            partePrincipal.Document.Save();
        }

        return rutaArchivo;
    }

    public string CrearExcelSimple(string? nombreArchivo = null)
    {
        var carpetaExcels = ObtenerCarpeta("DocumentosExcel");

        var nombreFinal = string.IsNullOrWhiteSpace(nombreArchivo)
            ? $"excel_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            : $"{LimpiarNombreArchivo(nombreArchivo)}.xlsx";

        var rutaArchivo = Path.Combine(carpetaExcels, nombreFinal);

        using (var documentoExcel = SpreadsheetDocument.Create(rutaArchivo, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = documentoExcel.AddWorkbookPart();
            workbookPart.Workbook = new S.Workbook();

            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new S.SheetData();

            var headerRow = new S.Row();
            headerRow.Append(
                CrearCeldaTexto("A1", "Concepto"),
                CrearCeldaTexto("B1", "Valor"));

            var row2 = new S.Row();
            row2.Append(
                CrearCeldaTexto("A2", "Generado con OpenXML"),
                CrearCeldaTexto("B2", DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss")));

            sheetData.Append(headerRow, row2);
            worksheetPart.Worksheet = new S.Worksheet(sheetData);
            worksheetPart.Worksheet.Save();

            var sheets = workbookPart.Workbook.AppendChild(new S.Sheets());
            var sheet = new S.Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = 1,
                Name = "Hoja1"
            };

            sheets.Append(sheet);
            workbookPart.Workbook.Save();
        }

        return rutaArchivo;
    }

    public string CrearPresentacionSimple(string? nombreArchivo = null)
    {
        var carpetaPresentaciones = ObtenerCarpeta("PresentacionesPpt");

        var nombreFinal = string.IsNullOrWhiteSpace(nombreArchivo)
            ? $"presentacion_{DateTime.Now:yyyyMMdd_HHmmss}.pptx"
            : $"{LimpiarNombreArchivo(nombreArchivo)}.pptx";

        var rutaArchivo = Path.Combine(carpetaPresentaciones, nombreFinal);

        using (var presentacion = PresentationDocument.Create(rutaArchivo, PresentationDocumentType.Presentation))
        {
            var presentationPart = presentacion.AddPresentationPart();
            presentationPart.Presentation = new P.Presentation();

            var slidePart = presentationPart.AddNewPart<SlidePart>();

            var shapeTree = new P.ShapeTree(
                new P.NonVisualGroupShapeProperties(
                    new P.NonVisualDrawingProperties { Id = 1U, Name = string.Empty },
                    new P.NonVisualGroupShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(new A.TransformGroup()),
                CrearShapeTexto(2U, "Titulo", "Presentacion generada con OpenXML", 457200, 457200, 8229600, 914400),
                CrearShapeTexto(3U, "Contenido", $"Fecha: {DateTime.Now:dd/MM/yyyy HH:mm:ss}", 457200, 1600200, 8229600, 914400));

            slidePart.Slide = new P.Slide(
                new P.CommonSlideData(shapeTree),
                new P.ColorMapOverride(new A.MasterColorMapping()));
            slidePart.Slide.Save();

            var slideIdList = presentationPart.Presentation.AppendChild(new P.SlideIdList());
            slideIdList.Append(new P.SlideId
            {
                Id = 256U,
                RelationshipId = presentationPart.GetIdOfPart(slidePart)
            });

            presentationPart.Presentation.Save();
        }

        return rutaArchivo;
    }

    private static P.Shape CrearShapeTexto(uint id, string nombre, string texto, long x, long y, long cx, long cy)
    {
        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = nombre },
                new P.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = x, Y = y },
                    new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
            new P.TextBody(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.Run(new A.Text(texto)),
                    new A.EndParagraphRunProperties())));
    }

    private static S.Cell CrearCeldaTexto(string referencia, string valor)
    {
        return new S.Cell
        {
            CellReference = referencia,
            DataType = S.CellValues.InlineString,
            InlineString = new S.InlineString(new S.Text(valor))
        };
    }

    private static string ObtenerCarpeta(string nombreSubcarpeta)
    {
        var carpeta = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "TrabajoInvestigacion",
            nombreSubcarpeta);

        Directory.CreateDirectory(carpeta);
        return carpeta;
    }

    private static string LimpiarNombreArchivo(string nombreArchivo)
    {
        var caracteresInvalidos = Path.GetInvalidFileNameChars();
        var nombreLimpio = new string(nombreArchivo
            .Where(c => !caracteresInvalidos.Contains(c))
            .ToArray())
            .Trim();

        return string.IsNullOrWhiteSpace(nombreLimpio) ? $"documento_{DateTime.Now:yyyyMMdd_HHmmss}" : nombreLimpio;
    }
}