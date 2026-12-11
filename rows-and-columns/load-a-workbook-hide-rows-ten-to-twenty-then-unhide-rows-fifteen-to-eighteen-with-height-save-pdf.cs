// Title: Hide rows 10‑20, unhide rows 15‑18 with a custom height, and export the worksheet to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide rows 10 to 20 then unhide rows 15 to 18 with specific height | How to set row height while unhiding rows in Aspose.Cells .NET | Export Excel to PDF after changing row visibility with Aspose.Cells for C# | C# code to hide a range of rows and later unhide a subset with custom height using Aspose.Cells | Aspose.Cells hide multiple rows and then unhide a subset before saving as PDF
// Tags: hide rows Aspose.Cells C# | unhide rows with custom height Aspose.Cells | row visibility manipulation Aspose.Cells | export worksheet to PDF Aspose.Cells | set row height Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowVisibilityDemo
{
    // The example loads an Excel workbook (creating a simple file if none exists), hides rows 10 through 20, unhides rows 15 through 18 while assigning each a height of 20 points, and then saves the modified worksheet as a PDF document using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Ensure the input file exists; create a simple workbook if it does not
                if (!File.Exists(inputPath))
                {
                    Workbook tempWorkbook = new Workbook();
                    Worksheet tempSheet = tempWorkbook.Worksheets[0];
                    tempSheet.Name = "Sheet1";
                    tempSheet.Cells["A1"].PutValue("Sample Data");
                    tempWorkbook.Save(inputPath, SaveFormat.Xlsx);
                }

                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide rows 10 to 20 (Excel rows are 1‑based, Cells API is 0‑based)
                for (int row = 9; row <= 19; row++) // rows 10‑20 inclusive
                {
                    worksheet.Cells.HideRow(row);
                }

                // Unhide rows 15 to 18 with a specific height (e.g., 20 points)
                double desiredHeight = 20.0; // height in points
                for (int row = 14; row <= 17; row++) // rows 15‑18 inclusive
                {
                    worksheet.Cells.UnhideRow(row, desiredHeight);
                }

                // Save the workbook as a PDF file
                workbook.Save(outputPath, SaveFormat.Pdf);

                Console.WriteLine($"Workbook processed successfully. PDF saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
