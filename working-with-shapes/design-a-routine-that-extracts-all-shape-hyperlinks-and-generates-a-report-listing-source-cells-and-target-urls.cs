using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for Shape class

namespace ShapeHyperlinkExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ShapeHyperlinkExtractor <input_excel_file> [output_report_file]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : "ShapeHyperlinksReport.csv";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare a list to hold report rows
                List<string> reportLines = new List<string>
                {
                    // CSV header
                    "Worksheet,ShapeName,SourceCell,HyperlinkUrl"
                };

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all shapes in the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Check if the shape has a hyperlink assigned
                        Hyperlink hyperlink = shape.Hyperlink;
                        if (hyperlink != null && !string.IsNullOrEmpty(hyperlink.Address))
                        {
                            // Determine the top‑left cell of the shape
                            int row = shape.UpperLeftRow;
                            int col = shape.UpperLeftColumn;
                            string sourceCell = sheet.Cells[row, col].Name; // e.g., "B3"

                            // Shape name (fallback to its type if not set)
                            string shapeName = !string.IsNullOrEmpty(shape.Name) ? shape.Name : shape.Type.ToString();

                            // Build CSV line (escape commas if needed)
                            string line = $"{EscapeCsv(sheet.Name)},{EscapeCsv(shapeName)},{EscapeCsv(sourceCell)},{EscapeCsv(hyperlink.Address)}";
                            reportLines.Add(line);
                        }
                    }
                }

                // Write the report to the output file
                File.WriteAllLines(outputPath, reportLines);
                Console.WriteLine($"Report generated successfully: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if it contains a comma,
        /// double quote, or line break. Existing double quotes are escaped by doubling them.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                field = field.Replace("\"", "\"\"");
                return $"\"{field}\"";
            }
            else
            {
                return field;
            }
        }
    }
}