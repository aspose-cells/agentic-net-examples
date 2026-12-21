// Title: How to define a full‑column named range and compute its average using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range that covers an entire column | C# calculate average of a column using a named range with Aspose.Cells | Set AVERAGE formula for a full column range in Aspose.Cells workbook | Save workbook after adding named range and average formula in Aspose.Cells .NET | Create range B:B and assign a name programmatically with Aspose.Cells
// Tags: full column named range Aspose.Cells | column average calculation using named range C# | programmatic range creation B:B Aspose.Cells | formula insertion AVERAGE MyColumn Aspose.Cells | workbook save Aspose.Cells Xlsx output

using System;
using Aspose.Cells;

namespace NamedRangeAverageDemo
{
    // The example creates a new workbook, fills cells B1:B10 with numbers, defines a named range that spans the entire column B (named "MyColumn"), inserts an =AVERAGE(MyColumn) formula into C1, evaluates the formula, prints the average, and saves the file as NamedRangeAverage.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample numeric data in column B (B1:B10)
                for (int row = 0; row < 10; row++)
                {
                    double value = (row + 1) * 10; // 10, 20, ..., 100
                    worksheet.Cells[row, 1].PutValue(value); // Column index 1 = column B
                }

                // Create a range that spans the entire column B
                // Resolve ambiguity by using the fully qualified Aspose.Cells.Range type
                Aspose.Cells.Range columnRange = worksheet.Cells.CreateRange("B:B");

                // Assign a name to the range (named range)
                columnRange.Name = "MyColumn";

                // Place a formula in cell C1 that calculates the average of the named range
                worksheet.Cells["C1"].Formula = "=AVERAGE(MyColumn)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve the calculated average value from C1
                double average = worksheet.Cells["C1"].DoubleValue;

                // Output the result to the console
                Console.WriteLine("Average of values in column B (named range 'MyColumn'): " + average);

                // Save the workbook to a file for verification
                string outputPath = "NamedRangeAverage.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
