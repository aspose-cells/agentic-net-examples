// Title: Load a one‑dimensional string array into the first column of an Excel worksheet using Aspose.Cells for .NET
// Common Searches: c# write string[] to first column of Excel with Aspose.Cells | asp.net populate worksheet cells from a one‑dimensional array starting at A1 | how to auto‑fit a column after inserting array data using Aspose.Cells C# | save workbook as xlsx after filling column from string array Aspose.Cells | loop through string array and put values into cells with Aspose.Cells
// Tags: populate worksheet column from string array Aspose.Cells | write one-dimensional array to Excel cells C# | auto-fit column after data insertion Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsArrayToCells
{
    // The example creates a new workbook, accesses the first worksheet, and writes each element of a one‑dimensional string array into successive rows of the first column (A1 onward). After inserting the data it auto‑fits the column and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Sample one‑dimensional string array
            string[] data = new string[]
            {
                "Apple",
                "Banana",
                "Cherry",
                "Date",
                "Elderberry"
            };

            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the Cells collection of the worksheet
                Cells cells = worksheet.Cells;

                // Load the array into cells starting at row 0, column 0 (A1)
                for (int i = 0; i < data.Length; i++)
                {
                    // Row index i, column index 0 (first column)
                    cells[i, 0].PutValue(data[i]);
                }

                // Optional: Auto‑fit the first column for better visibility
                worksheet.AutoFitColumn(0);

                // Save the workbook to a file
                string outputPath = "ArrayToCells.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Array successfully written to cells and saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
