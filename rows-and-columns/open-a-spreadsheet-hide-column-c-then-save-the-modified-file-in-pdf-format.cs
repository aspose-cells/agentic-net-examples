// Title: C# example: Hide column C in an Excel worksheet and save as PDF with Aspose.Cells
// Common Searches: Aspose.Cells C# hide specific column before converting Excel to PDF | How to programmatically hide column C in a worksheet using Aspose.Cells and export to PDF | C# code to hide a column in an Excel file and generate a PDF with Aspose.Cells | Hide Excel column with Aspose.Cells then save workbook as PDF | Aspose.Cells example for column visibility control during PDF conversion
// Tags: hide column using worksheet.Cells.HideColumn | export Excel to PDF with hidden columns Aspose.Cells | C# Aspose.Cells column visibility manipulation | convert workbook to PDF after column hide | Aspose.Cells PDF conversion with column C hidden

using System;
using Aspose.Cells;

// This C# sample loads an existing Excel workbook, hides column C (zero‑based index 2) on the first worksheet using the Cells.HideColumn method, and then saves the modified workbook directly to a PDF file with Aspose.Cells, including basic error handling for missing files.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Hide column C (zero‑based index 2)
            // There are two overloads: HideColumn(int columnIndex) and HideColumn(int columnIndex, bool hide)
            // Using the overload that only requires the column index will hide the column.
            worksheet.Cells.HideColumn(2);

            // Save the modified workbook as a PDF file
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully saved PDF to \"{outputPath}\" with column C hidden.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
