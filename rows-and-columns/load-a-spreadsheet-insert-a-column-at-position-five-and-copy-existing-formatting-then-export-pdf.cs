// Title: Insert a column at position five with formatting preserved and export the workbook to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# insert column at specific index and keep cell styles | How to copy column formatting after inserting a new column with Aspose.Cells | Save modified Excel workbook as PDF using Aspose.Cells .NET | Recalculate formulas after column insertion in Aspose.Cells | Create PDF from Excel after adding a column with Aspose.Cells
// Tags: add new column preserving formatting Aspose.Cells | duplicate column formatting Aspose.Cells | convert workbook to PDF Aspose.Cells .NET | trigger formula recalculation Aspose.Cells | ensure output directory exists Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// Loads an XLSX file, inserts a new column at zero‑based index 4, copies formatting from the original column, recalculates any dependent formulas, and saves the workbook as a PDF.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Insert a new column at position five (zero‑based index 4)
            worksheet.Cells.InsertColumn(4);

            // Copy data and formatting from the original column (now index 5) to the new column (index 4)
            // Using the overload that specifies the source Cells collection
            worksheet.Cells.CopyColumn(worksheet.Cells, 5, 4);

            // Re‑calculate formulas if any depend on column positions
            workbook.CalculateFormula();

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook as PDF
            workbook.Save(outputPdfPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully inserted column and saved PDF to \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during processing:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
