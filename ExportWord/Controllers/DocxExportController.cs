using Microsoft.AspNetCore.Mvc;

namespace DocxExport.Controllers
{
    [ApiController]
    [Route("[controller]")]
    public class DocxExportController : ControllerBase
    {
        private readonly ILogger<DocxExportController> _logger;

        public DocxExportController(ILogger<DocxExportController> logger)
        {
            _logger = logger;
        }

        [HttpGet("create-docx")]
        public IActionResult CreateWithDocX()
        {
            var stream = new MemoryStream();

            // Tạo document
            using (var document = Xceed.Words.NET.DocX.Create(stream))
            {
                document.InsertParagraph("Tiêu đề báo cáo")
                        .FontSize(20)
                        .Bold()
                        .Alignment = Xceed.Document.NET.Alignment.center;

                document.InsertParagraph("Nội dung chi tiết nằm ở đây...");

                document.Save();
            }

            stream.Position = 0;
            return File(stream,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "DocXFile.docx");
        }
    }
}
