// Title: How to define a full‑column named range and compute its average using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range for entire column B and use it in AVERAGE formula | calculate average of a column using a named range with Aspose.Cells .NET | set formula to reference a named range that spans a whole column in Aspose.Cells | C# Aspose.Cells example: create named range B:B and get average value | programmatically calculate column average with named range in Aspose.Cells workbook
// Tags: full column named range Aspose.Cells | AVERAGE formula with named range C# | worksheet.Cells.CreateRange column B | programmatic formula calculation Aspose.Cells | save workbook as Xlsx using Aspose.Cells

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NamedRangeAverageDemo
{
    // The sample creates a new Workbook, fills cells B1‑B10 with numbers 1‑10, defines a named range that covers the entire column B, assigns an AVERAGE formula referencing that named range to cell D1, forces formula evaluation, prints the computed average, and saves the file as NamedRangeAverage.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate numeric data in column B (index 1) – values 1..10
                for (int row = 0; row < 10; row++)
                {
                    worksheet.Cells[row, 1].PutValue(row + 1); // B1..B10
                }

                // 3. Create a named range that spans the entire column B
                AsposeRange columnRange = worksheet.Cells.CreateRange("B:B");
                columnRange.Name = "MyColumnRange";

                // 4. Use the named range in a formula to calculate the average
                Cell avgCell = worksheet.Cells["D1"];
                avgCell.Formula = "AVERAGE(MyColumnRange)";

                // Force calculation of all formulas
                workbook.CalculateFormula();

                // 5. Output the result
                Console.WriteLine($"Average of the values in the named range \"MyColumnRange\": {avgCell.Value}");

                // 6. Save the workbook for inspection
                string outputPath = "NamedRangeAverage.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Print any unexpected errors
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
