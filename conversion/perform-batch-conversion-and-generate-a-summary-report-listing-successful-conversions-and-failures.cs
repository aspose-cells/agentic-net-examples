// Title: C# batch conversion of mixed spreadsheet files to XLSX using Aspose.Cells Low‑Code API with a summary report of successes and failures
// Common Searches: how to convert a folder of .xls, .csv and .ods files to .xlsx in C# with Aspose.Cells | Aspose.Cells low‑code API batch processing example for multiple Excel formats | generate a text report of successful and failed spreadsheet conversions in C# | C# program to iterate over input directory and convert supported spreadsheets to XLSX | using SpreadsheetConverter.Process for bulk file format conversion in Aspose.Cells
// Tags: batch spreadsheet format conversion with Aspose.Cells Low‑Code API | convert .xls .xlsb .csv .ods to .xlsx C# | generate conversion summary report text file | handle unsupported file extensions during bulk conversion | populate sample workbooks for testing Aspose.Cells conversion

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.LowCode;

namespace BatchConversionDemo
{
    // The C# demo creates input and output folders, generates sample workbooks if none exist, then scans the input directory for supported spreadsheet formats (.xlsx, .xls, .xlsb, .csv, .ods). Each file is converted to .xlsx using Aspose.Cells.LowCode SpreadsheetConverter.Process. Successful conversions and any errors are collected, and a timestamped text report is written listing both successful and failed conversions.
    class Program
    {
        // Entry point
        static void Main(string[] args)
        {
            // Define directories
            string inputDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "InputFiles");
            string outputDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "OutputFiles");
            string reportPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ConversionReport.txt");

            // Ensure directories exist
            Directory.CreateDirectory(inputDir);
            Directory.CreateDirectory(outputDir);

            // If no input files exist, create a few sample workbooks for demonstration
            if (Directory.GetFiles(inputDir).Length == 0)
            {
                Console.WriteLine("No input files found. Creating sample workbooks...");
                CreateSampleWorkbooks(inputDir);
            }

            // Supported source extensions (add more if needed)
            var supportedExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                ".xlsx", ".xls", ".xlsb", ".csv", ".ods"
            };

            // Prepare result collections
            var successes = new List<string>();
            var failures = new List<(string File, string Error)>();

            // Process each file
            foreach (var filePath in Directory.GetFiles(inputDir))
            {
                string ext = Path.GetExtension(filePath);
                if (!supportedExtensions.Contains(ext))
                {
                    Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                    continue;
                }

                string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".xlsx";
                string outputFilePath = Path.Combine(outputDir, outputFileName);

                try
                {
                    // Use low‑code API for conversion
                    SpreadsheetConverter.Process(filePath, outputFilePath);
                    successes.Add($"{Path.GetFileName(filePath)} -> {outputFileName}");
                    Console.WriteLine($"Converted: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    failures.Add((Path.GetFileName(filePath), ex.Message));
                    Console.WriteLine($"Failed: {Path.GetFileName(filePath)} – {ex.Message}");
                }
            }

            // Generate summary report
            using (var writer = new StreamWriter(reportPath, false))
            {
                writer.WriteLine("=== Batch Conversion Summary ===");
                writer.WriteLine($"Timestamp: {DateTime.Now}");
                writer.WriteLine();

                writer.WriteLine("Successful Conversions:");
                if (successes.Count == 0)
                {
                    writer.WriteLine("  None");
                }
                else
                {
                    foreach (var line in successes)
                    {
                        writer.WriteLine($"  {line}");
                    }
                }

                writer.WriteLine();
                writer.WriteLine("Failed Conversions:");
                if (failures.Count == 0)
                {
                    writer.WriteLine("  None");
                }
                else
                {
                    foreach (var (file, error) in failures)
                    {
                        writer.WriteLine($"  {file} – Error: {error}");
                    }
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Conversion report written to: {reportPath}");
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }

        // Helper to create a few sample workbooks in different formats
        private static void CreateSampleWorkbooks(string folder)
        {
            // Sample data for all workbooks
            var sampleData = new[]
            {
                new { Sheet = "Products", Cells = new Dictionary<string, object>
                    {
                        {"A1", "Item"},
                        {"B1", "Price"},
                        {"A2", "Apple"},
                        {"B2", 2.5},
                        {"A3", "Orange"},
                        {"B3", 1.8},
                        {"A4", "Total:"},
                        {"B4", "=SUM(B2:B3)"}
                    }
                }
            };

            // Create .xlsx
            var wbXlsx = new Workbook();
            PopulateWorkbook(wbXlsx, sampleData);
            wbXlsx.Save(Path.Combine(folder, "Sample.xlsx"), SaveFormat.Xlsx);

            // Create .xls
            var wbXls = new Workbook();
            PopulateWorkbook(wbXls, sampleData);
            wbXls.Save(Path.Combine(folder, "Sample.xls"), SaveFormat.Excel97To2003);

            // Create .xlsb
            var wbXlsb = new Workbook();
            PopulateWorkbook(wbXlsb, sampleData);
            wbXlsb.Save(Path.Combine(folder, "Sample.xlsb"), SaveFormat.Xlsb);

            // Create .csv
            var wbCsv = new Workbook();
            PopulateWorkbook(wbCsv, sampleData);
            wbCsv.Save(Path.Combine(folder, "Sample.csv"), SaveFormat.CSV);

            // Create .ods
            var wbOds = new Workbook();
            PopulateWorkbook(wbOds, sampleData);
            wbOds.Save(Path.Combine(folder, "Sample.ods"), SaveFormat.ODS);
        }

        // Populates a workbook with the provided sample data
        private static void PopulateWorkbook(Workbook workbook, IEnumerable<dynamic> sheetsData)
        {
            foreach (var sheetInfo in sheetsData)
            {
                Worksheet sheet = workbook.Worksheets[workbook.Worksheets.Count - 1];
                sheet.Name = sheetInfo.Sheet;
                foreach (var kvp in sheetInfo.Cells)
                {
                    sheet.Cells[kvp.Key].PutValue(kvp.Value);
                }
                // Add a new sheet for next iteration if needed
                if (sheet != workbook.Worksheets[workbook.Worksheets.Count - 1])
                {
                    workbook.Worksheets.Add();
                }
            }
        }
    }
}
