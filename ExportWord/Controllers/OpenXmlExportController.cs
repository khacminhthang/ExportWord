using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Mvc;

namespace OpenXmlExport.Controllers
{
    [ApiController]
    [Route("[controller]")]
    public class OpenXmlExportController : ControllerBase
    {
        private readonly ILogger<OpenXmlExportController> _logger;

        public OpenXmlExportController(ILogger<OpenXmlExportController> logger)
        {
            _logger = logger;
        }

        [HttpGet("create-openxml")]
        public IActionResult CreateDoc()
        {
            var stream = new MemoryStream();

            // Tạo file Word trong bộ nhớ
            using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
            {
                MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                mainPart.Document = new DocumentFormat.OpenXml.Wordprocessing.Document();
                Body body = mainPart.Document.AppendChild(new Body());

                // Thêm một đoạn văn bản (Paragraph)
                DocumentFormat.OpenXml.Wordprocessing.Paragraph para = body.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Paragraph());
                DocumentFormat.OpenXml.Wordprocessing.Run run = para.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Run());
                run.AppendChild(new Text("Xin chào, đây là file tạo từ OpenXML SDK trong .NET 8!"));

                mainPart.Document.Save();
            }

            stream.Position = 0;
            return File(stream,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "OpenXmlFile.docx");
        }
    }
}
