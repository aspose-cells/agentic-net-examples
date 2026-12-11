// Title: C# example: hide columns 5‑8, set width for columns 6‑7, and export worksheet to PDF with Aspose.Cells
// Common Searches: Aspose.Cells C# hide a range of columns and then unhide specific columns before PDF export | How to set column width after unhiding columns using Aspose.Cells .NET | Export Excel to PDF while preserving hidden columns with Aspose.Cells in C# | C# code example for hiding columns 5‑8 and adjusting width of columns 6‑7 with Aspose.Cells
// Tags: column range hide Aspose.Cells C# | unhide columns set width Aspose.Cells | save worksheet as PDF Aspose.Cells | adjust column width after unhide Aspose.Cells | manage column visibility Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, hides columns 5‑8, unhides columns 6‑7 while setting their width to 15 characters, ensures the output folder exists, and saves the worksheet as a PDF using Aspose.Cells for .NET, with basic file‑existence checks and exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Verify the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0]; // work with the first sheet

            // Hide columns 5 through 8 (zero‑based indices 4‑7)
            for (int colIndex = 4; colIndex <= 7; colIndex++)
            {
                // Column.IsHidden is the correct property to hide a column
                worksheet.Cells.Columns[colIndex].IsHidden = true;
            }

            // Unhide columns 6 and 7 (indices 5 and 6) and set a specific width
            int[] columnsToUnhide = { 5, 6 };
            foreach (int colIndex in columnsToUnhide)
            {
                worksheet.Cells.Columns[colIndex].IsHidden = false;
                // Width is measured in character units; 15 is a typical readable width
                worksheet.Cells.SetColumnWidth(colIndex, 15);
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPdfPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Export the workbook to PDF
            workbook.Save(outputPdfPath, SaveFormat.Pdf);

            Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
