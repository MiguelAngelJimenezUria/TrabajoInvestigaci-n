namespace TrabajoInvestigación.Controller;

using Microsoft.AspNetCore.Mvc;
using TrabajoInvestigación.Services;

[ApiController]
[Route("api/demostracion")]
public class DemostraciónController : ControllerBase
{
    private readonly OpenXmlService _openXmlService;
    private readonly QuestPdfService _questPdfService;
    private readonly NpoiService _npoiService;

    public DemostraciónController(
        OpenXmlService openXmlService,
        QuestPdfService questPdfService,
        NpoiService npoiService)
    {
        _openXmlService = openXmlService;
        _questPdfService = questPdfService;
        _npoiService = npoiService;
    }

    [HttpPost("generar-word")]
    public IActionResult GenerarWord([FromQuery] string? nombreArchivo = null)
    {
        var rutaArchivo = _openXmlService.CrearDocumentoSimple(nombreArchivo);

        return Ok(new
        {
            mensaje = "Documento de Word creado correctamente.",
            rutaArchivo
        });
    }

    [HttpPost("generar-excel")]
    public IActionResult GenerarExcel([FromQuery] string? nombreArchivo = null)
    {
        var rutaArchivo = _openXmlService.CrearExcelSimple(nombreArchivo);

        return Ok(new
        {
            mensaje = "Archivo de Excel creado correctamente.",
            rutaArchivo
        });
    }

    [HttpPost("generar-ppt")]
    public IActionResult GenerarPpt([FromQuery] string? nombreArchivo = null)
    {
        var rutaArchivo = _openXmlService.CrearPresentacionSimple(nombreArchivo);

        return Ok(new
        {
            mensaje = "Presentacion de PowerPoint creada correctamente.",
            rutaArchivo
        });
    }

    [HttpPost("generar-pdf")]
    public IActionResult GenerarPdf([FromQuery] string? nombreArchivo = null)
    {
        var rutaArchivo = _questPdfService.CrearPdfSimple(nombreArchivo);

        return Ok(new
        {
            mensaje = "Documento PDF creado correctamente.",
            rutaArchivo
        });
    }

    [HttpPost("generar-npoi-excel")]
    public IActionResult GenerarNpoiExcel([FromQuery] string? nombreArchivo = null)
    {
        var rutaArchivo = _npoiService.CrearExcelSimple(nombreArchivo);

        return Ok(new
        {
            mensaje = "Archivo Excel creado con NPOI correctamente.",
            rutaArchivo
        });
    }
}