using System;
using Aspose.Cells;

namespace AsposeCellsArrayImport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define a two‑dimensional array of objects (double values)
                object[,] data = new object[,]
                {
                    { 10.5, 20.75, 30.0 },
                    { 40.25, 50.5, 60.75 },
                    { 70.0, 80.125, 90.25 }
                };

                // Import the array starting at row 5 (index 4) and column 2 (index 1)
                // Parameters: array, firstRow, firstColumn, isInsert (false = overwrite)
                worksheet.Cells.ImportTwoDimensionArray(data, 4, 1, false);

                // Save the workbook to a file
                string outputPath = "ArrayImportResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Array imported successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while importing the array:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}