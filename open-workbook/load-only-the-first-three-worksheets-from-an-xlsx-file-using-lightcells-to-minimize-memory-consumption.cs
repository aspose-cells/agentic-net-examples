// Title: Load an XLSX workbook, retain the first three worksheets, and save the trimmed file with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook and delete worksheets after the third sheet | How to keep only the first three sheets when opening an Excel file with Aspose.Cells | C# code to remove extra worksheets from an XLSX using Aspose.Cells before saving | Save a new Excel file containing only the first three worksheets with Aspose.Cells .NET | Efficiently trim worksheet count in a workbook loaded by Aspose.Cells
// Tags: load workbook and trim worksheets Aspose.Cells | retain first three sheets C# Aspose.Cells | remove worksheets beyond index Aspose.Cells | save filtered workbook XLSX Aspose.Cells | memory‑efficient worksheet selection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsLoadExample
{
    // The example checks for the input XLSX file, loads it with Aspose.Cells, removes all worksheets beyond the third one by iterating from the end to avoid index shifts, and saves the resulting workbook to a new file, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output_first_three.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook normally.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Total worksheets: {workbook.Worksheets.Count}");

                // Keep only the first three worksheets.
                int totalSheets = workbook.Worksheets.Count;
                if (totalSheets > 3)
                {
                    // Remove sheets from the end to avoid index shifting issues.
                    for (int i = totalSheets - 1; i >= 3; i--)
                    {
                        workbook.Worksheets.RemoveAt(i);
                    }
                }

                Console.WriteLine($"Worksheets after filtering: {workbook.Worksheets.Count}");

                // Save the resulting workbook to a new file.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with only the first three worksheets to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
