using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordRange = Microsoft.Office.Interop.Word.Range;

public static class McqQuestionGenerator
{
    private class SubjectRange
    {
        public string Subject { get; set; } = "";
        public int Start { get; set; }
        public int End { get; set; }
    }

    public static void McqGenerateQuestionDoc(
        string outputDirectoryPath, // Renamed parameter
        int questionNumber,
        string subjectList,
        string sequenceList)
    {
        if (questionNumber <= 0)
            throw new ArgumentException("questionNumber অবশ্যই ১ বা তার বেশি হতে হবে।", nameof(questionNumber));

        // Validate and prepare the output directory path
        if (string.IsNullOrWhiteSpace(outputDirectoryPath))
            throw new ArgumentException("Output directory path cannot be empty.", nameof(outputDirectoryPath));

        // Ensure the output directory exists, create if not
        if (!Directory.Exists(outputDirectoryPath))
        {
            try
            {
                Directory.CreateDirectory(outputDirectoryPath);
            }
            catch (Exception ex)
            {
                throw new ArgumentException($"Failed to create output directory '{outputDirectoryPath}'. {ex.Message}", nameof(outputDirectoryPath));
            }
        }

        // Determine the final file path for the generated document with a unique name
        string outputFileName = $"GeneratedQuestions_{DateTime.Now:yyyyMMdd_HHmmss}.docx";
        string finalDocPath = Path.Combine(outputDirectoryPath, outputFileName);

        // samplePath এর folder থেকে Sample.docx ধরা হচ্ছে // Original comment, no longer relevant to outputPath. Using samplePath.
        string samplePath = Path.Combine(Directory.GetCurrentDirectory(), "Question", "McqSample.docx");

        if (!File.Exists(samplePath))
            throw new FileNotFoundException("McqSample.docx পাওয়া যায়নি।", samplePath);

        // subjectList ও sequenceList parse করি
        var subjectRanges = BuildSubjectRanges(subjectList, sequenceList);

        Application wordApp = new Application();
        Document sampleDoc = null;
        Document outDoc = null;

        try
        {
            wordApp.Visible = false;

            // Sample.docx ওপেন
            sampleDoc = wordApp.Documents.Open(samplePath);
            if (sampleDoc.Tables.Count == 0)
                throw new Exception("Sample.docx এ কোনো Table পাওয়া যায়নি।");

            int sampleTableCount = sampleDoc.Tables.Count;

            // নতুন Document তৈরি
            outDoc = wordApp.Documents.Add();

            for (int q = 1; q <= questionNumber; q++)
            {
                int sourceIndex = ((q - 1) % sampleTableCount) + 1;

                Table srcTable = sampleDoc.Tables[sourceIndex];

                // Target doc এর end এ Range নিয়ে সেখানে paste করবো
                WordRange insertRange = outDoc.Content;
                insertRange.Collapse(WdCollapseDirection.wdCollapseEnd);

                // আলাদা Question গুলোর মাঝে একটু gap চাইলে:
                if (outDoc.Tables.Count > 0 || q > 1)
                {
                    insertRange.InsertParagraphAfter();
                    insertRange = outDoc.Content;
                    insertRange.Collapse(WdCollapseDirection.wdCollapseEnd);
                }

                srcTable.Range.Copy();
                insertRange.Paste();

                // সদ্য paste হওয়া table = শেষ table
                Table newTable = outDoc.Tables[outDoc.Tables.Count];

                // Question serial number বসানো (১ম row, ১ম column)
                try
                {
                    WordRange serialCell = newTable.Cell(1, 1).Range;
                    serialCell.Text = q.ToString();
                }
                catch
                {
                    // সিরিয়াল cell না থাকলে skip
                }

                // subject mapping থেকে subject নির্ধারণ
                string subject = GetSubjectForQuestion(q, subjectRanges);

                if (!string.IsNullOrWhiteSpace(subject))
                {
                    try
                    {
                        // ১ম row, ২য় column এ Subject Name
                        WordRange subjectCell = newTable.Cell(1, 2).Range;
                        subjectCell.Text = subject;
                    }
                    catch
                    {
                        // Subject cell না থাকলে skip
                    }
                }
            }

            // নতুন Question Doc সেভ
            outDoc.SaveAs2(finalDocPath); // Use the new finalDocPath
        }
        finally
        {
            if (outDoc != null)
            {
                outDoc.Close();
                Marshal.ReleaseComObject(outDoc);
            }
            if (sampleDoc != null)
            {
                sampleDoc.Close();
                Marshal.ReleaseComObject(sampleDoc);
            }

            wordApp.Quit();
            Marshal.ReleaseComObject(wordApp);
        }
    }

    // subjectList = "phy, chem"
    // sequenceList = "1-25,26-50"
    private static List<SubjectRange> BuildSubjectRanges(string subjectList, string sequenceList)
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
            throw new Exception("subjectList এবং sequenceList এ item সংখ্যা সমান হতে হবে।");

        var list = new List<SubjectRange>();

        for (int i = 0; i < subjects.Count; i++)
        {
            string subject = subjects[i];
            string seq = sequences[i];

            var parts = seq.Split('-', (char)StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length != 2 ||
                !int.TryParse(parts[0], out int start) ||
                !int.TryParse(parts[1], out int end) ||
                start <= 0 || end < start)
            {
                throw new Exception($"Sequence invalid: \"{seq}\"। ফরম্যাট হওয়া উচিত যেমন: 1-25");
            }

            list.Add(new SubjectRange
            {
                Subject = subject,
                Start = start,
                End = end
            });
        }

        return list;
    }

    private static string GetSubjectForQuestion(int qIndex, List<SubjectRange> ranges)
    {
        foreach (var r in ranges)
        {
            if (qIndex >= r.Start && qIndex <= r.End)
                return r.Subject;
        }
        return null;
    }
}
