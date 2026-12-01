// Title: Create a dynamic named range using an INDEX formula that references another cell in Aspose.Cells for .NET (C#)
// Common Searches: c# aspose.cells create named range that uses INDEX function | how to make a named range change based on another cell value in Aspose.Cells | set RefersTo property to INDEX formula in Aspose.Cells C# example | calculate all formulas after defining a dynamic named range with Aspose.Cells | save workbook containing a formula‑driven named range using Aspose.Cells
// Tags: INDEX RefersTo property Aspose.Cells | formula driven range based on cell value C# | calculate workbook formulas Aspose.Cells | save workbook as xlsx Aspose.Cells | create range with formula Aspose.Cells

using System;
using Aspose.Cells;

namespace DynamicNamedRangeDemo
{
    // The example creates a new workbook, fills column A with items, stores a row index in B1, defines a named range "DynamicValue" whose RefersTo uses an INDEX formula referencing A2:A11 and the value in B1, assigns this range to cell C1, calculates all formulas, prints the selector and result, and saves the workbook as DynamicNamedRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // Populate column A with sample data (A2:A11)
                for (int i = 0; i < 10; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue($"Item {i + 1}");
                }

                // Cell B1 will hold the row index for the INDEX function (1‑based)
                // For example, set it to 3 to retrieve the 3rd item from the list
                sheet.Cells["B1"].PutValue(3);

                // Define a named range "DynamicValue" that uses INDEX.
                // The formula points to the range A2:A11 and uses the row number from B1.
                // Note: The formula must start with an equal sign.
                int nameIndex = workbook.Worksheets.Names.Add("DynamicValue");
                Name dynamicName = workbook.Worksheets.Names[nameIndex];
                dynamicName.RefersTo = "=INDEX(Sheet1!$A$2:$A$11, Sheet1!$B$1)";

                // Use the named range in a cell formula (C1)
                sheet.Cells["C1"].Formula = "=DynamicValue";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the result to the console
                Console.WriteLine($"Value in B1 (row selector): {sheet.Cells["B1"].IntValue}");
                Console.WriteLine($"Result of named range (C1): {sheet.Cells["C1"].StringValue}");

                // Save the workbook to verify the result
                string outputPath = "DynamicNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
