using Microsoft.AspNetCore.Mvc;
using MiniSoftware;

namespace MiniWordExport.Controllers
{
    [ApiController]
    [Route("[controller]")]
    public class MiniWordExportController : ControllerBase
    {
        private readonly ILogger<MiniWordExportController> _logger;

        public MiniWordExportController(ILogger<MiniWordExportController> logger)
        {
            _logger = logger;
        }

        [HttpGet("export-report-miniword")]
        public IActionResult ExportReport()
        {
            // 1. Đường dẫn file mẫu (Template)
            var templatePath = "Templates/ReportTemplate.docx";

            // 2. Dữ liệu (Dictionary hoặc Object)
            var value = new Dictionary<string, object>
            {
                ["Title"] = "Báo Cáo Doanh Thu",
                ["CreatedDate"] = DateTime.Now.ToString("dd/MM/yyyy"),
                ["Manager"] = "Nguyễn Văn A",
                // Hỗ trợ cả danh sách (Table)
                ["Employees"] = new[]
                {
            new { Name = "Jack", Department = "HR" },
            new { Name = "Alan", Department = "IT" }
        }
            };

            // 3. Xuất ra MemoryStream để trả về client
            var memoryStream = new MemoryStream();
            MiniWord.SaveAsByTemplate(memoryStream, templatePath, value);
            memoryStream.Position = 0;

            // 4. Trả về file
            return File(memoryStream,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "BaoCao.docx");
        }

    }
}
