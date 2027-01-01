// Title: How to delete rows 60‑65 in an Excel worksheet and export the workbook to PDF with Aspose.Cells for .NET (C#)
// Common Searches: c# asp.net delete rows 60 to 65 in Excel using Aspose.Cells | aspocells remove specific rows and save workbook as PDF in .NET | example of deleting a range of rows from an Excel sheet then converting to PDF with Aspose.Cells | save edited Excel file as PDF after row deletion using Aspose.Cells C# | Aspose.Cells zero‑based row indexing when deleting rows in C#
// Tags: Aspose.Cells DeleteRows method C# | Excel worksheet row removal Aspose.Cells | Aspose.Cells PDF export C# | Zero‑based indexing Aspose.Cells rows | Convert modified workbook to PDF Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The C# program validates the input path, loads the Excel workbook with Aspose.Cells, deletes rows 60‑65 (zero‑based index 59, six rows) from the first worksheet, and saves the updated workbook as a PDF file named output.pdf, handling any exceptions that may occur.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file_path>");
            return;
        }

        string inputPath = args[0];
        string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the Excel workbook
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Delete rows 60 through 65 (1‑based indexing).
            // Aspose.Cells uses zero‑based indexing, so start at row index 59 and delete 6 rows.
            worksheet.Cells.DeleteRows(59, 6);

            // Save the modified workbook as a PDF file.
            // You can use default PDF options or customize them via PdfSaveOptions if needed.
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully saved PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
