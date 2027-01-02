using System;
using System.Drawing;
using Aspose.Cells;

namespace HighlightErrorCells
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output workbook
            const string outputPath = "HighlightedErrors.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // Populate sample data and formulas that will generate errors
                // ------------------------------------------------------------
                // Normal numeric values
                cells["A1"].PutValue(10);
                cells["B1"].PutValue(0);               // Will cause division by zero
                cells["C1"].Formula = "=A1/B1";        // #DIV/0! error

                cells["A2"].PutValue(5);
                cells["B2"].PutValue(2);
                cells["C2"].Formula = "=A2/B2";        // Valid result

                // VLOOKUP that returns #N/A
                cells["A4"].PutValue("Apple");
                cells["B4"].PutValue(100);
                cells["A5"].PutValue("Banana");
                cells["B5"].PutValue(200);
                cells["A6"].PutValue("Cherry");
                cells["B6"].PutValue(300);

                // Lookup for a value that does not exist
                cells["D4"].Formula = "=VLOOKUP(\"Orange\", A4:B6, 2, FALSE)";

                // Text function that returns #VALUE!
                cells["E1"].Formula = "=LEFT(12345, 2)";

                // Calculate all formulas so that error values are materialized
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // Add conditional formatting to highlight cells containing errors
                // ------------------------------------------------------------
                // Create a new conditional formatting collection
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection fcs = worksheet.ConditionalFormattings[cfIndex];

                // Define the range to which the rule will be applied (entire used range)
                // Here we simply cover rows 0-20 and columns 0-10 for demonstration
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    EndRow = 20,
                    StartColumn = 0,
                    EndColumn = 10
                };
                fcs.AddArea(area);

                // Add a condition of type ContainsErrors (highlights cells with formula errors)
                int conditionIndex = fcs.AddCondition(FormatConditionType.ContainsErrors);
                FormatCondition condition = fcs[conditionIndex];

                // Set the style that will be applied to error cells (e.g., red fill, white font)
                condition.Style.BackgroundColor = Color.Red;
                condition.Style.Font.Color = Color.White;
                condition.Style.Font.IsBold = true;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cells containing errors are highlighted in red.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}