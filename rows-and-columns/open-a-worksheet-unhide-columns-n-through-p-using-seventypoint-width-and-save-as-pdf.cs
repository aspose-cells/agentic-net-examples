// Title: Unhide columns N‑P, set a 70‑point width, and export the worksheet to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unhide columns N to P and set column width to 70 points | Export Excel worksheet to PDF after adjusting column widths with Aspose.Cells | Set column width in points for specific columns using Aspose.Cells .NET | Save workbook as PDF while ensuring hidden columns are visible in Aspose.Cells | Aspose.Cells column width 70 points unhide column before PDF conversion
// Tags: Aspose.Cells column width configuration | Aspose.Cells column unhide operation | Aspose.Cells export worksheet to PDF | C# adjust Excel column visibility | Aspose.Cells workbook PDF conversion

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    // The example loads an Excel workbook, unhides columns N through P by setting each column's width to 70 points (which automatically makes them visible), ensures the output folder exists, and then saves the worksheet as a PDF file, handling any runtime exceptions.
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
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (you can change the index or name as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Columns N (index 13) through P (index 15) inclusive
                for (int col = 13; col <= 15; col++)
                {
                    // Set the column width to 70 points (character width units)
                    // Setting a positive width automatically unhides the column
                    worksheet.Cells.SetColumnWidth(col, 70);
                }

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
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
