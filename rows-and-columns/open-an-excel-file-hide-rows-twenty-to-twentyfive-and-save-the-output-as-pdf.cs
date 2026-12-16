// Title: C# example: hide rows 20‑25 in an Excel worksheet and save as PDF with Aspose.Cells
// Common Searches: Aspose.Cells C# hide rows 20 to 25 before converting workbook to PDF | How to hide specific rows in an Excel worksheet and export to PDF using Aspose.Cells .NET | C# code to hide rows in Excel and generate PDF with Aspose.Cells library | Hide rows in first worksheet of Excel file and save as PDF using Aspose.Cells for .NET | Aspose.Cells hide rows example C# PDF export
// Tags: Aspose.Cells hide rows C# | Aspose.Cells PDF export C# | Worksheet.Rows.IsHidden property | Excel to PDF conversion with hidden rows | C# hide Excel rows before PDF generation

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    // The sample loads an existing Excel workbook, hides rows 20‑25 on the first worksheet by setting the IsHidden property, and then saves the modified workbook as a PDF file, with basic file‑existence checking and exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file (must exist in the working directory or provide a full path)
            const string inputFile = "input.xlsx";

            // Desired PDF output file
            const string outputFile = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found. Please ensure the file exists.");
                return;
            }

            try
            {
                // Load the workbook from the Excel file
                Workbook workbook = new Workbook(inputFile);

                // Work with the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide rows 20 through 25 (zero‑based indices 19‑24)
                for (int rowIndex = 19; rowIndex <= 24; rowIndex++)
                {
                    // Access rows via the Cells collection
                    worksheet.Cells.Rows[rowIndex].IsHidden = true;
                }

                // Save the workbook as a PDF file
                workbook.Save(outputFile, SaveFormat.Pdf);

                Console.WriteLine($"Successfully saved PDF to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
