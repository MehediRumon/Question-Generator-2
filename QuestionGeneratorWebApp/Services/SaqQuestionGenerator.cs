using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;

public static class SaqQuestionGenerator
{
    /// <summary>
    /// Generate SAQ documents using Microsoft.Office.Interop.Word based on sample doc and parameters.
    /// </summary>
    public static void CreateSaqQuestion(
        string outputDirectoryPath,
        int questionGenerateNumber,
        int questionMark,
        string subjectListBangla,   // CSV: "পদার্থবিজ্ঞান, রসায়ন"
        string subjectListEnglish,  // CSV: "Phy,Chem"
        string sequenceList         // e.g. "1-10,11-20"
    )
    {
        // Sample file path
        string saqSamplePath = Path.Combine(Directory.GetCurrentDirectory(), "Question", "SaqSample.docx");
        if (!File.Exists(saqSamplePath))
            throw new FileNotFoundException($"SaqSample.docx not found at '{saqSamplePath}'");

        // Prepare output dir
        Directory.CreateDirectory(outputDirectoryPath);

        // Parse subjects
        var bnSubjects = subjectListBangla.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(s => s.Trim()).ToList();
        var enSubjects = subjectListEnglish.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(s => s.Trim()).ToList();

        if (bnSubjects.Count != enSubjects.Count)
            throw new ArgumentException("subjectListBangla এবং subjectListEnglish এ উপাদানের সংখ্যা সমান হতে হবে।");

        // Parse ranges
        var ranges = ParseRanges(sequenceList); // returns List<(int start,int end)>

        // Extract questions from sample (paragraph/table aware)
        var sampleQ = ExtractQuestionsFromSampleInterop(saqSamplePath);
        if (sampleQ == null || sampleQ.Count == 0)
            throw new InvalidOperationException("SaqSample থেকে কোনও প্রশ্ন পাওয়া যায়নি।");

        // If requested questionGenerateNumber <= 0, interpret as: use full range size
        // We'll treat questionGenerateNumber as maximum questions per range (min(rangeSize, questionGenerateNumber) used).
        // For each subject and each range create a docx file
        Application wordApp = null;
        Document doc = null;

        try
        {
            wordApp = new Application();
            wordApp.DisplayAlerts = WdAlertLevel.wdAlertsNone;
            wordApp.Visible = false;

            for (int s = 0; s < bnSubjects.Count; s++)
            {
                string subjBn = bnSubjects[s];
                string subjEn = enSubjects[s];

                for (int ri = 0; ri < ranges.Count; ri++)
                {
                    var (start, end) = ranges[ri];
                    int rangeSize = Math.Abs(end - start) + 1;
                    int neededCount = rangeSize;
                    if (questionGenerateNumber > 0)
                        neededCount = Math.Min(rangeSize, questionGenerateNumber);

                    // filename
                    string outFileName = $"{subjEn}_{start}-{end}_Set{ri + 1}.docx";
                    string outPath = Path.Combine(outputDirectoryPath, outFileName);

                    // Create new document
                    doc = wordApp.Documents.Add();

                    for (int qi = 0; qi < neededCount; qi++)
                    {
                        // compute sample index and selected question
                        int sampleIndex = (ri * neededCount + qi) % sampleQ.Count;
                        var q = sampleQ[sampleIndex];

                        // create 4x2 table
                        Table tbl = doc.Tables.Add(doc.Range(doc.Content.End - 1, doc.Content.End - 1), 4, 2);
                        tbl.AllowAutoFit = true;
                        tbl.Borders.Enable = 1; // show borders

                        // set relative column widths (approx)
                        tbl.Columns[1].PreferredWidth = wordApp.CentimetersToPoints(10f); // left column ~10cm
                        tbl.Columns[2].PreferredWidth = wordApp.CentimetersToPoints(8f);  // right column ~8cm

                        // Row1: subject names (Bangla + English)
                        SetCellText(tbl, 1, 1, subjBn, fontName: "SutonnyMJ", fontSize: 14, bold: true);
                        SetCellText(tbl, 1, 2, subjEn, fontName: "Calibri", fontSize: 12, bold: true);

                        // Row2: Serial / Marks
                        int serialNumber = start + qi;
                        SetCellText(tbl, 2, 1, $"Serial: {serialNumber}", fontSize: 11);
                        SetCellText(tbl, 2, 2, $"Marks: {questionMark}", fontSize: 11);

                        // Row3: Question
                        // Use q.Bangla for left, q.English or q.Bangla for right
                        SetCellText(tbl, 3, 1, q.Bangla ?? q.Raw, fontName: "SutonnyMJ", fontSize: 12);
                        SetCellText(tbl, 3, 2, q.English ?? q.Bangla ?? q.Raw, fontSize: 11);

                        // Row4: Solution (if any)
                        SetCellText(tbl, 4, 1, q.SolutionBangla ?? "", fontName: "SutonnyMJ", fontSize: 11);
                        SetCellText(tbl, 4, 2, q.SolutionEnglish ?? "", fontSize: 11);

                        // insert a blank paragraph after table for spacing
                        var p = doc.Content.Paragraphs.Add(doc.Content.End - 1);
                        p.Range.Text = "\n";
                        p.Range.InsertParagraphAfter();

                        // release table COM object
                        Marshal.ReleaseComObject(tbl);
                    } // each question

                    // Save & close doc
                    doc.SaveAs2(outPath);
                    doc.Close();

                    Marshal.ReleaseComObject(doc);
                    doc = null;
                } // each range
            } // each subject
        }
        finally
        {
            if (doc != null)
            {
                try { doc.Close(); } catch { }
                Marshal.ReleaseComObject(doc);
            }
            if (wordApp != null)
            {
                wordApp.Quit();
                Marshal.ReleaseComObject(wordApp);
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }

    // Helper: set text into specific table cell with optional font props
    private static void SetCellText(Table tbl, int row, int col, string text, string fontName = null, float fontSize = 11f, bool bold = false)
    {
        var cell = tbl.Cell(row, col);
        cell.Range.Text = text ?? string.Empty;
        if (!string.IsNullOrEmpty(fontName))
            cell.Range.Font.Name = fontName;
        cell.Range.Font.Size = fontSize;
        cell.Range.Font.Bold = bold ? 1 : 0;
        // left align for Bengali in left column and left align others
        cell.Range.ParagraphFormat.Alignment = WdParagraphAlignment.wdAlignParagraphLeft;
        // release cell COM
        Marshal.ReleaseComObject(cell);
    }

    // Parse "1-10,11-20" => list of tuples
    private static List<(int start, int end)> ParseRanges(string sequenceList)
    {
        var outL = new List<(int, int)>();
        if (string.IsNullOrWhiteSpace(sequenceList)) return outL;
        var tokens = sequenceList.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var t in tokens)
        {
            var s = t.Trim();
            var parts = s.Split('-');
            if (parts.Length == 2 && int.TryParse(parts[0], out int a) && int.TryParse(parts[1], out int b))
            {
                outL.Add((a, b));
            }
            else
            {
                throw new ArgumentException($"Invalid range token: {s}. Expect format like 1-10.");
            }
        }
        return outL;
    }

    // Representation of sample question
    private class SampleQ { public string Raw; public string Bangla; public string English; public string SolutionBangla; public string SolutionEnglish; }

    /// <summary>
    /// Extract questions from sample doc using Interop. This method attempts:
    /// - If sample doc has tables, extract text per table row/block.
    /// - Else, group paragraphs by blank-line separators or numbered headings.
    /// </summary>
    private static List<SampleQ> ExtractQuestionsFromSampleInterop(string samplePath)
    {
        var results = new List<SampleQ>();
        Application app = null;
        Document doc = null;
        try
        {
            app = new Application();
            app.Visible = false;
            app.DisplayAlerts = WdAlertLevel.wdAlertsNone;

            doc = app.Documents.Open(samplePath, ReadOnly: true, Visible: false);

            // If document has tables and many tables, prefer table-based parsing:
            if (doc.Tables != null && doc.Tables.Count > 0)
            {
                // Heuristic: each table in sample might correspond to a question block or contain question data.
                for (int t = 1; t <= doc.Tables.Count; t++)
                {
                    Table table = doc.Tables[t];
                    // Combine all cell texts as one block
                    string combined = "";
                    for (int r = 1; r <= table.Rows.Count; r++)
                    {
                        for (int c = 1; c <= table.Columns.Count; c++)
                        {
                            combined += table.Cell(r, c).Range.Text.Replace("\a", "").Replace("\r", "").Trim() + " ";
                        }
                        combined += "\n";
                    }
                    results.Add(new SampleQ { Raw = combined.Trim(), Bangla = combined.Trim() });
                    Marshal.ReleaseComObject(table);
                }
            }
            else
            {
                // Paragraph-based grouping: group by blank paragraphs or numbered starts
                var paras = doc.Paragraphs;
                SampleQ cur = null;
                for (int i = 1; i <= paras.Count; i++)
                {
                    var pRange = paras[i].Range;
                    string txt = pRange.Text?.Trim();
                    if (string.IsNullOrWhiteSpace(txt))
                        continue;

                    // consider start of new question if paragraph starts with digit + '.' or '1)' or contains "Set-" etc.
                    bool isHeading = System.Text.RegularExpressions.Regex.IsMatch(txt, @"^\d+[\.\)]") ||
                                     txt.Contains("Set-") || txt.Contains("Set A") || txt.Contains("Set-A") || txt.StartsWith("পদার্থ") || txt.StartsWith("রসায়ন");

                    if (isHeading)
                    {
                        if (cur != null) results.Add(cur);
                        cur = new SampleQ { Raw = txt, Bangla = txt };
                    }
                    else
                    {
                        if (cur == null) cur = new SampleQ { Raw = txt, Bangla = txt };
                        else cur.Bangla = string.Concat(cur.Bangla, Environment.NewLine, txt);
                    }

                    Marshal.ReleaseComObject(pRange);
                }
                if (cur != null) results.Add(cur);
                Marshal.ReleaseComObject(paras);
            }

            // close doc
            doc.Close(false);
        }
        finally
        {
            if (doc != null) Marshal.ReleaseComObject(doc);
            if (app != null)
            {
                app.Quit();
                Marshal.ReleaseComObject(app);
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        // If still empty, try fallback: read all text and split by double newlines
        if (results.Count == 0)
        {
            var all = File.ReadAllText(samplePath);
            var blocks = all.Split(new[] { "\r\n\r\n", "\n\n" }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var b in blocks)
                results.Add(new SampleQ { Raw = b.Trim(), Bangla = b.Trim() });
        }

        return results;
    }
}
