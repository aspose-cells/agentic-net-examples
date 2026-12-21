// Title: How to unhide columns H‑J, set a 50‑point width, and save the workbook as PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column width in points and unhide columns before PDF export | C# code to unhide Excel columns H to J using Aspose.Cells and export to PDF | How to change column visibility and width with Aspose.Cells then save workbook as PDF | Unhide specific columns and set 50 point width in Aspose.Cells .NET example
// Tags: column width points Aspose.Cells | unhide columns Aspose.Cells C# | save workbook as PDF Aspose.Cells | column formatting prior to PDF conversion | adjust column visibility Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UnhideColumnsAndSavePdf
{
    // Loads an existing Excel file, sets columns H through J to a 50‑point width (which also unhides them), and then saves the modified workbook as a PDF, handling any runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (adjust index if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Columns H (index 7) through J (index 9)
                for (int col = 7; col <= 9; col++)
                {
                    // Set column width to 50 points (this also unhides the column)
                    worksheet.Cells.SetColumnWidth(col, 50);
                }

                // Save the workbook as PDF
                workbook.Save(outputPath, SaveFormat.Pdf);

                Console.WriteLine($"Successfully saved PDF to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
