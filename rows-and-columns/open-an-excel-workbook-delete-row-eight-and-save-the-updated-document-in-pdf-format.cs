// Title: Delete the eighth row from an Excel worksheet and save the workbook as a PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells delete specific row and export to PDF | How to remove row 8 from an Excel file and convert to PDF with Aspose.Cells | Aspose.Cells .NET example for deleting a row and saving as PDF | Programmatically delete a worksheet row and generate PDF using Aspose.Cells C# | Remove a row from Excel and save the modified workbook as PDF in C#
// Tags: delete row Aspose.Cells C# | worksheet row removal Aspose.Cells | convert Excel workbook to PDF Aspose.Cells | save workbook as PDF after row deletion Aspose.Cells | Aspose.Cells row deletion shift up

using System;
using System.IO;
using Aspose.Cells;

// The C# program loads an Excel file with Aspose.Cells, accesses the first worksheet, deletes the eighth row (zero‑based index 7) while shifting remaining rows up, ensures the output directory exists, and then saves the modified workbook as a PDF, handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0). Change the index if you need a different sheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Delete row eight (1‑based). Aspose.Cells uses zero‑based indexing, so row 8 is index 7.
            // The second parameter indicates whether to shift the rows up after deletion.
            worksheet.Cells.DeleteRow(7, true);

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook as a PDF file.
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"Successfully deleted row 8 and saved PDF to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
