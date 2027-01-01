// Title: Generate a CSV report of workbook and worksheet names with SmartArt shape counts using Aspose.Cells for .NET
// Common Searches: how to enumerate SmartArt shapes in Excel worksheets using Aspose.Cells C# | Aspose.Cells count SmartArt objects per worksheet and export to CSV | C# program to scan a folder for .xlsx files and list SmartArt shape counts | generate SmartArt shape report for multiple workbooks with Aspose.Cells | save worksheet SmartArt count to CSV file using Aspose.Cells .NET | detect SmartArt shapes in Excel files with Aspose.Cells and write summary report
// Tags: SmartArt shape enumeration Aspose.Cells | CSV export of SmartArt counts Aspose.Cells | directory scanning for Excel workbooks Aspose.Cells | worksheet Shapes collection SmartArt detection Aspose.Cells | OOXML workbook loading Aspose.Cells C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SmartArtReportGenerator
{
    // The C# utility scans a given folder for Excel workbooks (.xlsx, .xlsm, .xlsb, .xls), loads each file with Aspose.Cells, iterates through all worksheets, counts SmartArt shapes by checking the IsSmartArt property or SmartArtShape type, and compiles a CSV report containing the workbook name, worksheet title, and SmartArt count. The report is displayed on the console and saved as SmartArtReport.csv, with proper resource disposal.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder to scan for workbooks.
            string folderPath;
            if (args.Length > 0 && Directory.Exists(args[0]))
            {
                folderPath = args[0];
            }
            else
            {
                folderPath = Directory.GetCurrentDirectory();
                Console.WriteLine($"No valid folder argument supplied. Using current directory: {folderPath}");
            }

            // Supported workbook extensions (SmartArt is only present in OOXML formats).
            string[] extensions = new[] { ".xlsx", ".xlsm", ".xlsb", ".xls" };

            // Collect all workbook files.
            List<string> workbookFiles = new List<string>();
            foreach (string ext in extensions)
            {
                try
                {
                    workbookFiles.AddRange(Directory.GetFiles(folderPath, "*" + ext, SearchOption.TopDirectoryOnly));
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while searching for files with extension '{ext}': {ex.Message}");
                }
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            // Prepare report data.
            var reportLines = new List<string>();
            reportLines.Add("Workbook,Worksheet,SmartArtCount");

            foreach (string filePath in workbookFiles)
            {
                string workbookName = Path.GetFileName(filePath);
                Workbook workbook = null;
                try
                {
                    workbook = new Workbook(filePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook '{workbookName}': {ex.Message}");
                    continue;
                }

                try
                {
                    int sheetCount = workbook.Worksheets.Count;
                    for (int i = 0; i < sheetCount; i++)
                    {
                        Worksheet sheet = workbook.Worksheets[i];
                        string sheetName = sheet.Name;

                        int smartArtCount = 0;
                        ShapeCollection shapes = sheet.Shapes;
                        foreach (Shape shape in shapes)
                        {
                            // The IsSmartArt property is reliable for OOXML files.
                            // Additionally, we can check the runtime type.
                            if (shape.IsSmartArt || shape is SmartArtShape)
                            {
                                smartArtCount++;
                            }
                        }

                        reportLines.Add($"{EscapeCsv(workbookName)},{EscapeCsv(sheetName)},{smartArtCount}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing workbook '{workbookName}': {ex.Message}");
                }
                finally
                {
                    // Explicitly release resources.
                    workbook?.Dispose();
                }
            }

            // Output report to console.
            Console.WriteLine("\nSmartArt Shapes Report:");
            foreach (var line in reportLines)
            {
                Console.WriteLine(line);
            }

            // Write report to CSV file in the same folder.
            string reportPath = Path.Combine(folderPath, "SmartArtReport.csv");
            try
            {
                File.WriteAllLines(reportPath, reportLines);
                Console.WriteLine($"\nReport saved to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write report file: {ex.Message}");
            }
        }

        private static string EscapeCsv(string field)
        {
            if (field == null)
                return "";

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}
