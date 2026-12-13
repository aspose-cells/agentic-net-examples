// Title: Export only the first and third worksheets of an Excel file to PDF with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export selected worksheets to PDF | How to save specific sheets from an XLSX as PDF using Aspose.Cells | Aspose.Cells remove a worksheet before PDF conversion in .NET | Save only certain Excel tabs to PDF with Aspose.Cells C# example | Export Excel workbook to PDF while excluding middle sheet using Aspose.Cells
// Tags: worksheet filtering for PDF output Aspose.Cells | C# remove middle sheet before PDF generation | Aspose.Cells selective sheet conversion to PDF | Excel to PDF conversion with sheet exclusion .NET | Aspose.Cells workbook manipulation for PDF export

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadAndSavePdf
{
    // The C# program checks for the input XLSX file, loads it into an Aspose.Cells Workbook, removes the worksheet at index 1 when more than two sheets exist (leaving only sheets 0 and 2), and then saves the modified workbook as a PDF to the specified output path, handling any exceptions that occur.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (default load options)
                Workbook workbook = new Workbook(inputPath);

                // Remove the middle sheet (index 1) to keep only sheets 0 and 2
                if (workbook.Worksheets.Count > 2)
                {
                    workbook.Worksheets.RemoveAt(1);
                }

                // Save the workbook as PDF
                workbook.Save(outputPath, SaveFormat.Pdf);

                Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
