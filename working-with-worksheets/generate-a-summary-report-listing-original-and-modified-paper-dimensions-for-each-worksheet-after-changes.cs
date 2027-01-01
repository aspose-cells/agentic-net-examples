using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace PaperDimensionReport
{
    // Simple DTO to hold dimension information for a worksheet
    internal class WorksheetPaperInfo
    {
        public string WorksheetName { get; set; } = string.Empty;
        public PaperSizeType OriginalPaperSize { get; set; }
        public double OriginalPaperWidth { get; set; }
        public double OriginalPaperHeight { get; set; }
        public PaperSizeType ModifiedPaperSize { get; set; }
        public double ModifiedPaperWidth { get; set; }
        public double ModifiedPaperHeight { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Expected arguments:
            //   args[0] - path to the source workbook (required)
            //   args[1] - path to the output workbook after modifications (optional)
            //   args[2] - path to the CSV summary report (optional)
            // ------------------------------------------------------------
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: PaperDimensionReport <inputWorkbookPath> [outputWorkbookPath] [reportCsvPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "Modified_" + Path.GetFileName(inputPath));
            string reportPath = args.Length > 2
                ? args[2]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "PaperDimensionsReport.csv");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<WorksheetPaperInfo> reportData = new List<WorksheetPaperInfo>();

                // Iterate through each worksheet
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    // Capture original dimensions
                    PageSetup ps = ws.PageSetup;
                    PaperSizeType origSize = ps.PaperSize;
                    double origWidth = ps.PaperWidth;   // In points (1 point = 1/72 inch)
                    double origHeight = ps.PaperHeight; // In points

                    // Decide on new dimensions.
                    // For demonstration we change the paper size to A4 if it is not already A4.
                    // This will automatically adjust the width and height.
                    PaperSizeType newSize = origSize != PaperSizeType.PaperA4 ? PaperSizeType.PaperA4 : origSize;
                    ps.PaperSize = newSize; // Changing the enum updates width/height internally.

                    // Capture modified dimensions
                    PaperSizeType modSize = ps.PaperSize;
                    double modWidth = ps.PaperWidth;
                    double modHeight = ps.PaperHeight;

                    // Store the information
                    reportData.Add(new WorksheetPaperInfo
                    {
                        WorksheetName = ws.Name,
                        OriginalPaperSize = origSize,
                        OriginalPaperWidth = origWidth,
                        OriginalPaperHeight = origHeight,
                        ModifiedPaperSize = modSize,
                        ModifiedPaperWidth = modWidth,
                        ModifiedPaperHeight = modHeight
                    });
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to: {outputPath}");

                // Write CSV report
                WriteCsvReport(reportPath, reportData);
                Console.WriteLine($"Summary report written to: {reportPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <summary>
        /// Writes the collected worksheet paper information to a CSV file.
        /// </summary>
        /// <param name="filePath">Destination CSV file path.</param>
        /// <param name="data">List of worksheet paper info.</param>
        private static void WriteCsvReport(string filePath, List<WorksheetPaperInfo> data)
        {
            try
            {
                using (StreamWriter writer = new StreamWriter(filePath, false))
                {
                    // Header
                    writer.WriteLine("WorksheetName,OriginalPaperSize,OriginalWidth(pts),OriginalHeight(pts),ModifiedPaperSize,ModifiedWidth(pts),ModifiedHeight(pts)");

                    // Rows
                    foreach (var item in data)
                    {
                        string line = string.Join(",",
                            EscapeCsv(item.WorksheetName),
                            item.OriginalPaperSize,
                            item.OriginalPaperWidth.ToString("F2"),
                            item.OriginalPaperHeight.ToString("F2"),
                            item.ModifiedPaperSize,
                            item.ModifiedPaperWidth.ToString("F2"),
                            item.ModifiedPaperHeight.ToString("F2"));
                        writer.WriteLine(line);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write CSV report: {ex.Message}");
            }
        }

        /// <summary>
        /// Escapes a CSV field if it contains commas, quotes, or new lines.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n"))
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            return field;
        }
    }
}