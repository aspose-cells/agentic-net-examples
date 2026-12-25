using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DefineNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data in the range B2:D20
                Cells cells = sheet.Cells;
                for (int row = 1; row <= 19; row++) // B2 is row index 1
                {
                    for (int col = 1; col <= 3; col++) // Columns B (1) to D (3)
                    {
                        cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Create the range B2:D20 and assign a name
                AsposeRange salesRange = cells.CreateRange("B2", "D20");
                salesRange.Name = "SalesData";

                // Retrieve the named range to verify it was created
                AsposeRange retrievedRange = workbook.Worksheets.GetRangeByName("SalesData");
                if (retrievedRange != null)
                {
                    Console.WriteLine($"Named range 'SalesData' created with address: {retrievedRange.RefersTo}");
                }
                else
                {
                    Console.WriteLine("Failed to retrieve the named range 'SalesData'.");
                }

                // Save the workbook to a file
                string outputPath = "SalesDataNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}