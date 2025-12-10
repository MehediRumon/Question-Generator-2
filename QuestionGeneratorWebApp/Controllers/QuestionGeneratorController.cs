using Microsoft.AspNetCore.Mvc;
using System.IO;

namespace QuestionGeneratorWebApp.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class QuestionGeneratorController : ControllerBase
    {
        private readonly IWebHostEnvironment _env;
        private readonly ILogger<QuestionGeneratorController> _logger;

        public QuestionGeneratorController(IWebHostEnvironment env, ILogger<QuestionGeneratorController> logger)
        {
            _env = env;
            _logger = logger;
        }

        [HttpPost("generate-mcq")]
        public IActionResult GenerateMcq([FromBody] McqGenerationRequest request)
        {
            try
            {
                var outputPath = Path.Combine(_env.ContentRootPath, "Generated");
                Directory.CreateDirectory(outputPath);

                McqQuestionGenerator.McqGenerateQuestionDoc(
                    outputPath,
                    request.QuestionNumber,
                    request.SubjectList,
                    request.SequenceList
                );

                var files = Directory.GetFiles(outputPath, "GeneratedQuestions_*.docx")
                    .OrderByDescending(f => System.IO.File.GetCreationTime(f))
                    .ToList();

                if (files.Count > 0)
                {
                    var latestFile = files[0];
                    var fileName = Path.GetFileName(latestFile);
                    return Ok(new { success = true, fileName = fileName, message = "MCQ document generated successfully!" });
                }

                return BadRequest(new { success = false, message = "Failed to generate document." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error generating MCQ document");
                return StatusCode(500, new { success = false, message = $"Error: {ex.Message}" });
            }
        }

        [HttpPost("generate-saq")]
        public IActionResult GenerateSaq([FromBody] SaqGenerationRequest request)
        {
            try
            {
                var outputPath = Path.Combine(_env.ContentRootPath, "Generated");
                Directory.CreateDirectory(outputPath);

                SaqQuestionGenerator.CreateSaqQuestion(
                    outputPath,
                    request.QuestionNumber,
                    request.QuestionMark,
                    request.SubjectListBangla,
                    request.SubjectListEnglish,
                    request.SequenceList
                );

                var files = Directory.GetFiles(outputPath, "*.docx")
                    .OrderByDescending(f => System.IO.File.GetCreationTime(f))
                    .ToList();

                if (files.Count > 0)
                {
                    var generatedFiles = files.Take(5).Select(f => Path.GetFileName(f)).ToList();
                    return Ok(new { success = true, files = generatedFiles, message = "SAQ documents generated successfully!" });
                }

                return BadRequest(new { success = false, message = "Failed to generate documents." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error generating SAQ document");
                return StatusCode(500, new { success = false, message = $"Error: {ex.Message}" });
            }
        }

        [HttpPost("add-answer-tag")]
        public async Task<IActionResult> AddAnswerTag(IFormFile file)
        {
            try
            {
                if (file == null || file.Length == 0)
                    return BadRequest(new { success = false, message = "No file uploaded." });

                var uploadsPath = Path.Combine(_env.ContentRootPath, "Uploads");
                Directory.CreateDirectory(uploadsPath);

                var filePath = Path.Combine(uploadsPath, file.FileName);

                using (var stream = new FileStream(filePath, FileMode.Create))
                {
                    await file.CopyToAsync(stream);
                }

                AddAnswerTagToDoc(filePath);

                var fileName = Path.GetFileName(filePath);
                return Ok(new { success = true, fileName = fileName, message = "Answer tags added successfully!" });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error adding answer tags");
                return StatusCode(500, new { success = false, message = $"Error: {ex.Message}" });
            }
        }

        [HttpPost("add-subject-name")]
        public async Task<IActionResult> AddSubjectName(IFormFile file, [FromForm] string subjectList, [FromForm] string sequenceList)
        {
            try
            {
                if (file == null || file.Length == 0)
                    return BadRequest(new { success = false, message = "No file uploaded." });

                var uploadsPath = Path.Combine(_env.ContentRootPath, "Uploads");
                Directory.CreateDirectory(uploadsPath);

                var filePath = Path.Combine(uploadsPath, file.FileName);

                using (var stream = new FileStream(filePath, FileMode.Create))
                {
                    await file.CopyToAsync(stream);
                }

                AddSubjectNameToDoc(filePath, subjectList, sequenceList);

                var fileName = Path.GetFileName(filePath);
                return Ok(new { success = true, fileName = fileName, message = "Subject names added successfully!" });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error adding subject names");
                return StatusCode(500, new { success = false, message = $"Error: {ex.Message}" });
            }
        }

        [HttpGet("download/{fileName}")]
        public IActionResult Download(string fileName)
        {
            try
            {
                var generatedPath = Path.Combine(_env.ContentRootPath, "Generated", fileName);
                var uploadsPath = Path.Combine(_env.ContentRootPath, "Uploads", fileName);

                string filePath = null;
                if (System.IO.File.Exists(generatedPath))
                    filePath = generatedPath;
                else if (System.IO.File.Exists(uploadsPath))
                    filePath = uploadsPath;

                if (filePath == null)
                    return NotFound(new { success = false, message = "File not found." });

                var bytes = System.IO.File.ReadAllBytes(filePath);
                return File(bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", fileName);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error downloading file");
                return StatusCode(500, new { success = false, message = $"Error: {ex.Message}" });
            }
        }

        // Helper methods from original Program.cs
        private void AddAnswerTagToDoc(string filePath)
        {
            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();
            Microsoft.Office.Interop.Word.Document doc = null;

            try
            {
                wordApp.Visible = false;
                doc = wordApp.Documents.Open(filePath);

                var optionRowMap = new Dictionary<string, int>()
                {
                    { "a", 3 },
                    { "b", 4 },
                    { "c", 5 },
                    { "d", 6 }
                };

                foreach (Microsoft.Office.Interop.Word.Table table in doc.Tables)
                {
                    try
                    {
                        string ans = table.Cell(8, 1).Range.Text;
                        ans = ans.Replace("\r", "").Replace("\a", "").Trim().ToLower();

                        if (!optionRowMap.ContainsKey(ans))
                            continue;

                        int targetRow = optionRowMap[ans];

                        if (targetRow > table.Rows.Count)
                            continue;

                        for (int col = 1; col <= 2 && col <= table.Columns.Count; col++)
                        {
                            try
                            {
                                Microsoft.Office.Interop.Word.Range cellRange = table.Cell(targetRow, col).Range;

                                string original = cellRange.Text;
                                string originalClean = original
                                    .Replace("\r", "")
                                    .Replace("\a", "")
                                    .Trim();

                                if (string.IsNullOrWhiteSpace(originalClean))
                                    continue;

                                Microsoft.Office.Interop.Word.Font f = cellRange.Font;
                                string name = f.Name;
                                string nameBi = f.NameBi;
                                string nameFE = f.NameFarEast;

                                bool isSutonny =
                                    string.Equals(name, "SutonnyMJ", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(nameBi, "SutonnyMJ", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(nameFE, "SutonnyMJ", StringComparison.OrdinalIgnoreCase);

                                cellRange.Text = "Answer";

                                if (isSutonny)
                                {
                                    cellRange.Font.Name = "Times New Roman";
                                    cellRange.Font.NameBi = "Times New Roman";
                                    cellRange.Font.NameFarEast = "Times New Roman";
                                }
                                else
                                {
                                    cellRange.Font.Name = name;
                                    cellRange.Font.NameBi = nameBi;
                                    cellRange.Font.NameFarEast = nameFE;
                                }
                            }
                            catch
                            {
                                continue;
                            }
                        }
                    }
                    catch
                    {
                        continue;
                    }
                }

                doc.Save();
            }
            finally
            {
                if (doc != null)
                {
                    doc.Close();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                }

                wordApp.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            }
        }

        private void AddSubjectNameToDoc(string filePath, string subjectList, string sequenceList)
        {
            var subjects = subjectList
                            .Split(',', (char)StringSplitOptions.RemoveEmptyEntries)
                            .Select(s => s.Trim())
                            .ToList();

            var sequences = sequenceList
                            .Split(',', (char)StringSplitOptions.RemoveEmptyEntries)
                            .Select(s => s.Trim())
                            .ToList();

            if (subjects.Count != sequences.Count)
                throw new Exception("subjects and sequences must have equal counts!");

            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application();
            Microsoft.Office.Interop.Word.Document doc = null;

            try
            {
                wordApp.Visible = false;
                doc = wordApp.Documents.Open(filePath);

                int tableIndex = 0;

                foreach (Microsoft.Office.Interop.Word.Table table in doc.Tables)
                {
                    tableIndex++;

                    for (int i = 0; i < subjects.Count; i++)
                    {
                        string subject = subjects[i];
                        string seq = sequences[i];

                        var parts = seq.Split('-', (char)StringSplitOptions.RemoveEmptyEntries);
                        if (parts.Length != 2 ||
                            !int.TryParse(parts[0], out int start) ||
                            !int.TryParse(parts[1], out int end))
                        {
                            continue;
                        }

                        if (tableIndex >= start && tableIndex <= end)
                        {
                            try
                            {
                                Microsoft.Office.Interop.Word.Range cellRange = table.Cell(1, 2).Range;
                                cellRange.Text = subject;
                            }
                            catch
                            {
                            }
                        }
                    }
                }

                doc.Save();
            }
            finally
            {
                if (doc != null)
                {
                    doc.Close();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                }

                wordApp.Quit();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
            }
        }
    }

    public class McqGenerationRequest
    {
        public int QuestionNumber { get; set; } = 100;
        public string SubjectList { get; set; } = "phy, chem, math, bio";
        public string SequenceList { get; set; } = "1-25,26-50,51-75,76-100";
    }

    public class SaqGenerationRequest
    {
        public int QuestionNumber { get; set; } = 100;
        public int QuestionMark { get; set; } = 2;
        public string SubjectListBangla { get; set; } = "পদার্থবিজ্ঞান, রসায়ন";
        public string SubjectListEnglish { get; set; } = "Phy,Chem";
        public string SequenceList { get; set; } = "1-50,51-100";
    }
}
