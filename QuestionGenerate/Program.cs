using Microsoft.Office.Interop.Word;
using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Task = System.Threading.Tasks.Task;

namespace WordTableInsertion
{
    class Program
    {
        static void Main(string[] args)
        {
            string defaultDocumentPath = @"C:\Users\..\..\Question\100 MCQ\doc\A3 MCQ-Phy-100.docx";
            string defaultOutputFilePath = @"D:\..\..\Question\"; // New default for output
            string defaultSubjectList = "phy, chem, math, bio";
            string defaultSubjectListBangla = "পদার্থবিজ্ঞান, রসায়ন"; // CSV: "পদার্থবিজ্ঞান, রসায়ন"
            string defaultSubjectListEnglish = "Phy,Chem"; // CSV: "Phy,Chem"
            string defaultSequenceList = "1-25,26-50,51-75,76-100";
            int defaultQuestionNumber = 100;

            while (true)
            {
                Console.WriteLine("\n-------------------------------------------");
                Console.WriteLine("          Question Generate                  ");
                Console.WriteLine("-------------------------------------------");
                Console.WriteLine("\nSelect an option:");
                Console.WriteLine("1. Mcq Question Add Answer");
                Console.WriteLine("2. Mcq Question Add Subject Name with Serial");
                Console.WriteLine("3. Generate Mcq Question"); // Renamed for clarity
                Console.WriteLine("4. Generate Saq Question"); // New option
                Console.WriteLine("5. Exit Application");      // Shifted exit option
                Console.WriteLine("-------------------------------------------");
                Console.Write("Enter your choice (1, 2, 3, 4, or 5): ");

                string choice = Console.ReadLine();
                Console.WriteLine("-------------------------------------------");

                switch (choice)
                {
                    case "1":
                        Console.WriteLine("\n--- Add Answer Tag ---");
                        Console.WriteLine($"Example File Path: {defaultDocumentPath}");
                        Console.Write("Enter File Path: ");
                        string answerTagFilePath = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(answerTagFilePath))
                        {
                            answerTagFilePath = defaultDocumentPath;
                            Console.WriteLine($"(Using default path: {answerTagFilePath})");
                        }

                        CancellationTokenSource cts1 = new CancellationTokenSource();
                        Task busyIndicatorTask1 = ShowBusyIndicator("Processing document", cts1.Token);

                        try
                        {
                            AddAnswerTagToDoc(answerTagFilePath);
                            Console.WriteLine($"\nSUCCESS: Answer tags added successfully to: {answerTagFilePath}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"\nERROR: Failed to add answer tags. {ex.Message}");
                        }
                        finally
                        {
                            cts1.Cancel();
                            busyIndicatorTask1.Wait(); // Wait for the indicator to finish
                            Console.SetCursorPosition(0, Console.CursorTop); // Reset cursor position
                            Console.Write(new string(' ', Console.WindowWidth)); // Clear the line where indicator was
                            Console.SetCursorPosition(0, Console.CursorTop - 1); // Move back up after clearing
                        }
                        Console.WriteLine("-------------------------------------------");
                        break;
                    case "2":
                        Console.WriteLine("\n--- Add Subject Name with Serial ---");
                        Console.WriteLine($"Example File Path: {defaultDocumentPath}");
                        Console.Write("Enter File Path: ");
                        string subjectNameFilePath = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(subjectNameFilePath))
                        {
                            subjectNameFilePath = defaultDocumentPath;
                            Console.WriteLine($"(Using default path: {subjectNameFilePath})");
                        }

                        Console.WriteLine($"\nExample Subject List: {defaultSubjectList}");
                        Console.Write("Enter subject list: ");
                        string subjectListInput = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(subjectListInput))
                        {
                            subjectListInput = defaultSubjectList;
                            Console.WriteLine($"(Using default subject list: {subjectListInput})");
                        }

                        Console.WriteLine($"\nExample Serial List: {defaultSequenceList}");
                        Console.Write("Enter Serial list: ");
                        string sequenceListInput = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(sequenceListInput))
                        {
                            sequenceListInput = defaultSequenceList;
                            Console.WriteLine($"(Using default Serial list: {sequenceListInput})");
                        }

                        CancellationTokenSource cts2 = new CancellationTokenSource();
                        Task busyIndicatorTask2 = ShowBusyIndicator("Processing document", cts2.Token);

                        try
                        {
                            AddSubjectNameToDoc(subjectNameFilePath, subjectListInput, sequenceListInput);
                            Console.WriteLine($"\nSUCCESS: Subject names added successfully to: {subjectNameFilePath}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"\nERROR: Failed to add subject names. {ex.Message}");
                        }
                        finally
                        {
                            cts2.Cancel();
                            busyIndicatorTask2.Wait(); // Wait for the indicator to finish
                            Console.SetCursorPosition(0, Console.CursorTop); // Reset cursor position
                            Console.Write(new string(' ', Console.WindowWidth)); // Clear the line where indicator was
                            Console.SetCursorPosition(0, Console.CursorTop - 1); // Move back up after clearing
                        }
                        Console.WriteLine("-------------------------------------------");
                        break;
                    case "3":
                        Console.WriteLine("\n--- Generate Question Document ---");
                        Console.WriteLine($"Example Output Folder Path: {defaultOutputFilePath}");
                        Console.Write("Enter output folder path: ");
                        string outputDirectoryPath = Console.ReadLine(); // Renamed variable
                        outputDirectoryPath = outputDirectoryPath
                                        .Replace("\"", "")   // remove quotes if pasted with quotes
                                        .Replace("\r", "")   // remove accidental carriage return
                                        .Replace("\n", "")   // remove newline
                                        .Trim();
                        if (string.IsNullOrWhiteSpace(outputDirectoryPath))
                        {
                            outputDirectoryPath = defaultOutputFilePath;
                            Console.WriteLine($"(Using default output path: {outputDirectoryPath})");
                        }
                        else if (Directory.Exists(outputDirectoryPath))
                        {
                            Console.WriteLine($"(Using default output path: {outputDirectoryPath})");
                        }

                        Console.WriteLine($"Example Number of Questions: {defaultQuestionNumber}");
                        Console.Write("Enter number of questions: ");
                        string qNumInput = Console.ReadLine();
                        int questionNumber = defaultQuestionNumber;
                        if (!string.IsNullOrWhiteSpace(qNumInput) && !int.TryParse(qNumInput, out questionNumber))
                        {
                            Console.WriteLine("Invalid number. Using default: 100 questions.");
                            questionNumber = defaultQuestionNumber;
                        }
                        else if (questionNumber <= 0)
                        {
                            Console.WriteLine("Number of Serial must be positive. Using default: 100 questions.");
                            questionNumber = defaultQuestionNumber;
                        }
                        Console.WriteLine($"(Using {questionNumber} questions)");


                        Console.WriteLine($"\nExample Subject List: {defaultSubjectList}");
                        Console.Write("Enter subject list: ");
                        string genSubjectListInput = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(genSubjectListInput))
                        {
                            genSubjectListInput = defaultSubjectList;
                            Console.WriteLine($"(Using default subject list: {genSubjectListInput})");
                        }

                        Console.WriteLine($"\nExample Serial List: {defaultSequenceList}");
                        Console.Write("Enter Serial list: ");
                        string genSequenceListInput = Console.ReadLine();
                        if (string.IsNullOrWhiteSpace(genSequenceListInput))
                        {
                            genSequenceListInput = defaultSequenceList;
                            Console.WriteLine($"(Using default Serial list: {genSequenceListInput})");
                        }

                        CancellationTokenSource cts3 = new CancellationTokenSource();
                        Task busyIndicatorTask3 = ShowBusyIndicator("Generating document", cts3.Token);

                        try
                        {
                            McqQuestionGenerator.McqGenerateQuestionDoc(outputDirectoryPath, questionNumber, genSubjectListInput, genSequenceListInput);
                            Console.WriteLine($"\nSUCCESS: Document generated successfully in folder: {outputDirectoryPath}"); // Updated message
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"\nERROR: Failed to generate document. {ex.Message}");
                        }
                        finally
                        {
                            cts3.Cancel();
                            busyIndicatorTask3.Wait(); // Wait for the indicator to finish
                            Console.SetCursorPosition(0, Console.CursorTop); // Reset cursor position
                            Console.Write(new string(' ', Console.WindowWidth)); // Clear the line where indicator was
                            Console.SetCursorPosition(0, Console.CursorTop - 1); // Move back up after clearing
                        }
                        Console.WriteLine("-------------------------------------------");
                        break;
                    case "4":
                        Console.WriteLine("\n--- Generate SAQ Question Document ---");
                        Console.WriteLine($"Example Output Folder Path: {defaultOutputFilePath}");
                        Console.Write("Enter output folder path: ");
                        string saqOutputDirectoryPath = Console.ReadLine();
                        saqOutputDirectoryPath = saqOutputDirectoryPath?
                                    .Replace("\"", "")
                                    .Replace("\r", "")
                                    .Replace("\n", "")
                                    .Trim();

                        if (string.IsNullOrWhiteSpace(saqOutputDirectoryPath))
                        {
                            saqOutputDirectoryPath = defaultOutputFilePath;
                            Console.WriteLine($"(Using default output path: {saqOutputDirectoryPath})");
                        }
                        else if (!Directory.Exists(saqOutputDirectoryPath))
                        {
                            try
                            {
                                Directory.CreateDirectory(saqOutputDirectoryPath);
                                Console.WriteLine($"Created output directory: {saqOutputDirectoryPath}");
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"ERROR: Could not create directory {saqOutputDirectoryPath}. {ex.Message}");
                                saqOutputDirectoryPath = defaultOutputFilePath;
                                Console.WriteLine($"(Falling back to default output path: {saqOutputDirectoryPath})");
                            }
                        }

                        // ------------------------
                        // Number of Questions
                        // ------------------------
                        Console.WriteLine($"Example Number of Questions: {defaultQuestionNumber}");
                        Console.Write("Enter number of questions: ");
                        string saqNumInput = Console.ReadLine();
                        int saqQuestionNumber = defaultQuestionNumber;

                        if (!string.IsNullOrWhiteSpace(saqNumInput) && !int.TryParse(saqNumInput, out saqQuestionNumber))
                        {
                            Console.WriteLine("Invalid number. Using default: 100 questions.");
                            saqQuestionNumber = defaultQuestionNumber;
                        }
                        else if (saqQuestionNumber <= 0)
                        {
                            Console.WriteLine("Number must be positive. Using default: 100 questions.");
                            saqQuestionNumber = defaultQuestionNumber;
                        }

                        Console.WriteLine($"(Using {saqQuestionNumber} questions)");

                        // ------------------------
                        // Question Mark Input
                        // ------------------------
                        Console.Write("Enter question mark (e.g., 2, 3, 5): ");
                        string qMarkInput = Console.ReadLine();
                        int questionMark = 2;

                        if (!string.IsNullOrWhiteSpace(qMarkInput) && !int.TryParse(qMarkInput, out questionMark))
                        {
                            Console.WriteLine("Invalid mark. Using default: 2");
                            questionMark = 2;
                        }

                        // ------------------------
                        // Subject List Bangla
                        // ------------------------
                        Console.WriteLine($"\nExample Subject List (Bangla): {defaultSubjectListBangla}");
                        Console.Write("Enter Bangla subject list: ");
                        string subjectListBangla = Console.ReadLine();

                        if (string.IsNullOrWhiteSpace(subjectListBangla))
                        {
                            subjectListBangla = defaultSubjectListBangla;
                            Console.WriteLine($"(Using default Bangla subject list: {subjectListBangla})");
                        }

                        // ------------------------
                        // Subject List English
                        // ------------------------
                        Console.WriteLine($"\nExample Subject List (English): {defaultSubjectListEnglish}");
                        Console.Write("Enter English subject list: ");
                        string subjectListEnglish = Console.ReadLine();

                        if (string.IsNullOrWhiteSpace(subjectListEnglish))
                        {
                            subjectListEnglish = defaultSubjectListEnglish;
                            Console.WriteLine($"(Using default English subject list: {subjectListEnglish})");
                        }

                        // ------------------------
                        // Sequence List
                        // ------------------------
                        Console.WriteLine($"\nExample Serial/Sequence List: {defaultSequenceList}");
                        Console.Write("Enter sequence list: ");
                        string sequenceList = Console.ReadLine();

                        if (string.IsNullOrWhiteSpace(sequenceList))
                        {
                            sequenceList = defaultSequenceList;
                            Console.WriteLine($"(Using default sequence list: {sequenceList})");
                        }

                        // Busy indicator
                        CancellationTokenSource cts4 = new CancellationTokenSource();
                        Task busyIndicatorTask4 = ShowBusyIndicator("Generating SAQ document", cts4.Token);

                        try
                        {
                            SaqQuestionGenerator.CreateSaqQuestion(
                                saqOutputDirectoryPath,
                                saqQuestionNumber,
                                questionMark,
                                subjectListBangla,
                                subjectListEnglish,
                                sequenceList
                            );

                            Console.WriteLine($"\nSUCCESS: SAQ document generated successfully in folder: {saqOutputDirectoryPath}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"\nERROR: Failed to generate SAQ document. {ex.Message}");
                        }
                        finally
                        {
                            cts4.Cancel();
                            busyIndicatorTask4.Wait();

                            Console.SetCursorPosition(0, Console.CursorTop);
                            Console.Write(new string(' ', Console.WindowWidth));
                            Console.SetCursorPosition(0, Console.CursorTop - 1);
                        }

                        Console.WriteLine("-------------------------------------------");
                        break;

                    case "5": // Updated case for Exit
                        Console.WriteLine("\nExiting application. Goodbye!");
                        Console.WriteLine("-------------------------------------------");
                        return;
                    default:
                        Console.WriteLine("\nInvalid choice. Please enter '1', '2', '3', '4', or '5'.");
                        Console.WriteLine("-------------------------------------------");
                        break;
                }
                Console.WriteLine("\nPress any key to continue to the main menu...");
                Console.ReadKey(true); // Wait for a key press before showing the menu again
                Console.Clear(); // Clear console for cleaner display
            }
        }

        // Animated busy indicator for console
        static Task ShowBusyIndicator(string message, CancellationToken cancellationToken)
        {
            return Task.Run(() =>
            {
                string[] frames = { "/", "-", "\\", "|" };
                int frameIndex = 0;
                int currentLineCursor = Console.CursorTop;
                Console.Write($"\n{message} ");

                while (!cancellationToken.IsCancellationRequested)
                {
                    Console.SetCursorPosition(Console.CursorLeft, currentLineCursor + 1); // Stay on current line for indicator
                    Console.Write(frames[frameIndex]);
                    Console.SetCursorPosition(Console.CursorLeft - 1, currentLineCursor + 1); // Move cursor back over the indicator frame
                    frameIndex = (frameIndex + 1) % frames.Length;
                    Thread.Sleep(100);
                }
                Console.SetCursorPosition(0, currentLineCursor + 1); // Move cursor to start of indicator line
                Console.Write(new string(' ', Console.WindowWidth)); // Clear the indicator line
                Console.SetCursorPosition(0, currentLineCursor + 1); // Move cursor back
            });
        }


        static void AddAnswerTagToDoc(string filePath)
        {
            Application wordApp = new Application();
            Document doc = null;

            try
            {
                wordApp.Visible = false;
                doc = wordApp.Documents.Open(filePath);

                // Answer mapping according to row index (1-based for Interop)
                var optionRowMap = new System.Collections.Generic.Dictionary<string, int>()
                {
                    { "a", 3 }, // 3rd row
                    { "b", 4 }, // 4th row
                    { "c", 5 }, // 5th row
                    { "d", 6 }  // 6th row
                };

                foreach (Table table in doc.Tables)
                {
                    try
                    {
                        // 8th row, 1st column contains a/b/c/d
                        string ans = table.Cell(8, 1).Range.Text;
                        ans = ans.Replace("\r", "").Replace("\a", "").Trim().ToLower();

                        if (!optionRowMap.ContainsKey(ans))
                            continue;

                        int targetRow = optionRowMap[ans];

                        // সেফটি: টেবিলে row / column যথেষ্ট আছে কি না
                        if (targetRow > table.Rows.Count)
                            continue;

                        // Clear and write "Answer" in both Bangla & English option cells
                        // কিন্তু cell blank হলে কিছু করব না
                        for (int col = 1; col <= 2 && col <= table.Columns.Count; col++)
                        {
                            try
                            {
                                Range cellRange = table.Cell(targetRow, col).Range;

                                // আগের টেক্সট পড়ি এবং clean করি
                                string original = cellRange.Text;
                                string originalClean = original
                                    .Replace("\r", "")
                                    .Replace("\a", "")
                                    .Trim();

                                // যদি option blank হয় → কিছুই করব না
                                if (string.IsNullOrWhiteSpace(originalClean))
                                    continue;

                                // আগের font নামগুলো ধরে রাখি
                                Font f = cellRange.Font;
                                string name = f.Name;
                                string nameBi = f.NameBi;
                                string nameFE = f.NameFarEast;

                                // আগের font SutonnyMJ কি না detect
                                bool isSutonny =
                                    string.Equals(name, "SutonnyMJ", System.StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(nameBi, "SutonnyMJ", System.StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(nameFE, "SutonnyMJ", System.StringComparison.OrdinalIgnoreCase);

                                // Replace existing text completely
                                cellRange.Text = "Answer";

                                if (isSutonny)
                                {
                                    // আগেরটা SutonnyMJ হলে → এখন Times New Roman
                                    cellRange.Font.Name = "Times New Roman";
                                    cellRange.Font.NameBi = "Times New Roman";
                                    cellRange.Font.NameFarEast = "Times New Roman";
                                }
                                else
                                {
                                    // অন্য font হলে আগেরটাই রাখি
                                    cellRange.Font.Name = name;
                                    cellRange.Font.NameBi = nameBi;
                                    cellRange.Font.NameFarEast = nameFE;
                                }
                            }
                            catch
                            {
                                // কোনো বিশেষ কলামে সমস্যা থাকলে শুধু ওই কলাম skip
                                continue;
                            }
                        }
                    }
                    catch
                    {
                        // পুরো টেবিলেই যদি কোনো structure issue থাকে, তাহলে শুধু ওই টেবিল skip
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
                    Marshal.ReleaseComObject(doc);
                }

                wordApp.Quit();
                Marshal.ReleaseComObject(wordApp);
            }
        }

        static void AddSubjectNameToDoc(string filePath, string subjectList, string sequenceList)
        {
            // subjects → "phy, chem, math, bio"
            var subjects = subjectList
                            .Split(',', (char)StringSplitOptions.RemoveEmptyEntries)
                            .Select(s => s.Trim())
                            .ToList();

            // sequences → "1-25,26-50,51-75,76-100"
            var sequences = sequenceList
                            .Split(',', (char)StringSplitOptions.RemoveEmptyEntries)
                            .Select(s => s.Trim())
                            .ToList();

            if (subjects.Count != sequences.Count)
                throw new Exception("subjects এবং sequences সংখ্যা সমান হতে হবে!");

            Application wordApp = new Application();
            Document doc = null;

            try
            {
                wordApp.Visible = false;
                doc = wordApp.Documents.Open(filePath);

                int tableIndex = 0;

                foreach (Table table in doc.Tables)
                {
                    tableIndex++;

                    for (int i = 0; i < subjects.Count; i++)
                    {
                        string subject = subjects[i];
                        string seq = sequences[i];

                        // sequence split → "1-25"
                        var parts = seq.Split('-', (char)StringSplitOptions.RemoveEmptyEntries);
                        if (parts.Length != 2 ||
                            !int.TryParse(parts[0], out int start) ||
                            !int.TryParse(parts[1], out int end))
                        {
                            continue;
                        }

                        // চেক করি table index সেই sequence-এর মধ্যে পড়ে কি না
                        if (tableIndex >= start && tableIndex <= end)
                        {
                            try
                            {
                                // 1st row, 2nd column — Subject Cell
                                Range cellRange = table.Cell(1, 2).Range;
                                cellRange.Text = subject;
                            }
                            catch
                            {
                                // table structure mismatch হলে skip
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
                    Marshal.ReleaseComObject(doc);
                }

                wordApp.Quit();
                Marshal.ReleaseComObject(wordApp);
            }
        }



    }
}

