// Title: Export an Excel workbook to CSV while removing line breaks from cell values using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to CSV replace newline characters in cells | How to strip CR and LF from Excel cells during CSV conversion with Aspose | C# code example to clean line breaks in Excel sheet before saving as CSV | Remove embedded line breaks from Excel data when generating CSV using Aspose.Cells | Export Excel to CSV without multiline cell content in .NET
// Tags: Aspose.Cells CSV export remove line breaks | replace newline characters in Excel cells C# | clean string cell values before CSV conversion Aspose | handle CRLF in Excel to CSV conversion .NET | process string cells Aspose.Cells CSV output

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToCsv
{
    // The program loads an Excel workbook with Aspose.Cells, calculates all formulas, iterates through each worksheet and cell, replaces any CR, LF, or CRLF characters in string cells with a single space, and saves the modified workbook as a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Error: Input workbook path is required.");
                    Console.WriteLine("Usage: ExportWorkbookToCsv.exe <inputWorkbookPath> [outputCsvPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    string directory = Path.GetDirectoryName(Path.GetFullPath(inputPath));
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                    outputPath = Path.Combine(directory, fileNameWithoutExt + ".csv");
                }

                // Load the workbook
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are calculated so we work with final values
                workbook.CalculateFormula();

                // Process each worksheet and each cell
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Only process string cells
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;
                                if (original != null && (original.Contains("\n") || original.Contains("\r")))
                                {
                                    // Replace CRLF, LF, and CR with a single space
                                    string cleaned = original.Replace("\r\n", " ")
                                                            .Replace("\n", " ")
                                                            .Replace("\r", " ");
                                    cell.PutValue(cleaned);
                                }
                            }
                        }
                    }
                }

                // Save as CSV
                Console.WriteLine($"Saving CSV to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Csv);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
