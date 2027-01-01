// Title: Unhide Row 12, Set Its Height to 20 Points, and Export an Excel Workbook to PDF Using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unhide row 12 and set height before exporting to PDF | how to set row height to 20 points in an Excel file with Aspose.Cells | export Excel worksheet to PDF after changing row visibility using Aspose.Cells | C# command‑line program to load an Excel file, modify row visibility, and save as PDF | Aspose.Cells example for unhiding rows and generating PDF output
// Tags: unhide specific row Aspose.Cells C# | set row height points Aspose.Cells | save workbook as PDF Aspose.Cells | row visibility manipulation before PDF export Aspose.Cells | zero‑based row index handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// This C# console example loads an Excel workbook, accesses the first worksheet, unhides row 12 (zero‑based index 11), sets its height to 20 points, and then saves the workbook as a PDF file. It demonstrates proper row visibility handling, height adjustment, and PDF export using Aspose.Cells for .NET, with basic file‑existence checks and exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input Excel file path and output PDF file path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_path> <output_pdf_path>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (modify index if a different sheet is needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Row numbers are zero‑based; row 12 corresponds to index 11
            int rowIndex = 11;

            // Unhide the row and set its height to 20 points
            var row = worksheet.Cells.Rows[rowIndex];
            row.IsHidden = false;   // Correct property to control visibility
            row.Height = 20;

            // Save the workbook as a PDF file
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully processed '{inputPath}'.");
            Console.WriteLine($"Row 12 unhidden with height 20 points and saved as PDF to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
