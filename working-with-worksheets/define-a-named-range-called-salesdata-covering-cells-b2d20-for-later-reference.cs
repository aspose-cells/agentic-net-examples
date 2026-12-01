// Title: Define and retrieve a named range 'SalesData' covering B2:D20 in an Aspose.Cells .NET workbook
// Common Searches: how to create a named range for B2:D20 using Aspose.Cells in C# | Aspose.Cells example retrieving a named range by its name | populate a named range with sample data using Aspose.Cells .NET | save a workbook that contains a named range to an XLSX file with Aspose.Cells | get row and column count of a named range in Aspose.Cells C#
// Tags: Aspose.Cells create named range C# | Aspose.Cells get range dimensions | Aspose.Cells fill range with data | Aspose.Cells save workbook XLSX | Aspose.Cells named range API

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NamedRangeDemo
{
    // The sample creates a new workbook, defines the cell block B2:D20 on the first worksheet, assigns it the name 'SalesData', retrieves the named range to display its address and size, fills each cell in the range with sample text, and saves the workbook as 'NamedRangeDemo.xlsx' using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the range B2:D20
                AsposeRange salesRange = worksheet.Cells.CreateRange("B2", "D20");

                // Assign a name to the range
                salesRange.Name = "SalesData";

                // Retrieve the named range from the workbook
                AsposeRange retrievedRange = workbook.Worksheets.GetRangeByName("SalesData");
                if (retrievedRange != null)
                {
                    Console.WriteLine($"Named range 'SalesData' created successfully.");
                    Console.WriteLine($"Address: {retrievedRange.RefersTo}");
                    Console.WriteLine($"First row index (zero‑based): {retrievedRange.FirstRow}");
                    Console.WriteLine($"First column index (zero‑based): {retrievedRange.FirstColumn}");
                    Console.WriteLine($"Row count: {retrievedRange.RowCount}");
                    Console.WriteLine($"Column count: {retrievedRange.ColumnCount}");
                }
                else
                {
                    Console.WriteLine("Failed to retrieve the named range 'SalesData'.");
                }

                // Fill the range with sample data
                int rowCount = salesRange.RowCount;
                int colCount = salesRange.ColumnCount;
                for (int r = 0; r < rowCount; r++)
                {
                    for (int c = 0; c < colCount; c++)
                    {
                        salesRange[r, c].PutValue($"R{r + 2}C{c + 2}");
                    }
                }

                // Save the workbook
                string outputPath = "NamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
