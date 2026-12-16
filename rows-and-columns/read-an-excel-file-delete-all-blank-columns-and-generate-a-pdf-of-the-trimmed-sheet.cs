// Title: C# code to remove all empty columns from an Excel worksheet and save the result as a PDF with Aspose.Cells
// Common Searches: C# Aspose.Cells delete empty columns before PDF export | How to trim blank columns in an Excel file using Aspose.Cells .NET | Convert cleaned Excel worksheet to PDF with Aspose.Cells in C# | Remove blank columns from workbook and generate PDF programmatically | Aspose.Cells example for deleting blank columns and saving as PDF
// Tags: Aspose.Cells delete blank columns C# | export worksheet to PDF Aspose.Cells | remove empty columns Excel .NET | save trimmed workbook as PDF using Aspose | column range IsBlank Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DeleteBlankColumnsAndConvertToPdf
{
    // The sample loads an Excel file with Aspose.Cells, scans columns from right to left, deletes any column whose range is blank using IsBlank, and then saves the cleaned worksheet as a PDF in the same folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: DeleteBlankColumnsAndConvertToPdf <input_excel_file_path>");
                return;
            }

            string inputPath = args[0];

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Define output PDF path (same folder, same name but .pdf extension)
            string outputPdfPath = Path.ChangeExtension(inputPath, ".pdf");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Verify that the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Work with the first worksheet (modify as needed for multiple sheets)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range to limit the column scan
                int maxColumn = cells.MaxColumn; // zero‑based index of the last used column
                int maxRow = cells.MaxRow;       // zero‑based index of the last used row

                // Iterate from the last column to the first column.
                // Deleting from right to left prevents index shifting problems.
                for (int col = maxColumn; col >= 0; col--)
                {
                    // Create a range that represents the whole column within the used rows
                    AsposeRange columnRange = cells.CreateRange(0, col, maxRow + 1, 1);

                    // If the column contains no data, delete it
                    if (columnRange.IsBlank())
                    {
                        // Delete the column; updateReference set to true to keep formulas consistent
                        cells.DeleteColumn(col, true);
                        Console.WriteLine($"Deleted blank column: {CellsHelper.ColumnIndexToName(col)}");
                    }
                }

                // Save the trimmed workbook as PDF
                workbook.Save(outputPdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF successfully generated: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
