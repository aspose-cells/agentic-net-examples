// Title: Recalculate all workbook formulas after applying AboveAverage conditional formatting with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# recalculate workbook formulas after adding AboveAverage conditional formatting | How to force formula update in a .NET Excel file after applying conditional formatting with Aspose.Cells | C# example using Workbook.CalculateFormula to refresh formulas after conditional formatting in Aspose.Cells | Refresh dependent formulas after conditional formatting in Aspose.Cells for .NET | CalculateFormula method usage after conditional formatting in Aspose.Cells C#
// Tags: Workbook.CalculateFormula method Aspose.Cells | AboveAverage conditional formatting Aspose.Cells C# | refresh dependent formulas .NET Excel workbook | save workbook as Xlsx after recalculation Aspose.Cells | apply conditional formatting and recalculate formulas Aspose.Cells

using System;
using Aspose.Cells;

namespace ConditionalFormattingRecalcDemo
{
    // The example creates a new Workbook, fills cells A1:B5 with product names and sales values, adds SUM and AVERAGE formulas in B6 and B7, applies an AboveAverage conditional formatting to the sales range (B2:B5) with a light‑green background, then calls Workbook.CalculateFormula() to recompute all formulas before outputting the results and saving the file as ConditionalFormattingRecalcDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(150);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(200);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(120);
                cells["A5"].PutValue("Date");
                cells["B5"].PutValue(180);

                // Add a formula that sums the sales column
                cells["B6"].Formula = "=SUM(B2:B5)";
                // Add a formula that calculates the average sales
                cells["B7"].Formula = "=AVERAGE(B2:B5)";

                // Apply conditional formatting: highlight cells in B2:B5 that are above average
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection fcs = sheet.ConditionalFormattings[cfIndex];

                // Define the range for the conditional formatting
                CellArea area = new CellArea
                {
                    StartRow = 1,   // B2 (zero‑based index)
                    EndRow = 4,     // B5
                    StartColumn = 1,
                    EndColumn = 1
                };
                fcs.AddArea(area);

                // Add a condition of type "AboveAverage"
                int conditionIndex = fcs.AddCondition(FormatConditionType.AboveAverage);
                FormatCondition condition = fcs[conditionIndex];

                // Set the style to be applied when the condition is true
                condition.Style.BackgroundColor = System.Drawing.Color.LightGreen;

                // OPTIONAL: customize the AboveAverage settings (default is true)
                condition.AboveAverage.IsAboveAverage = true;
                condition.AboveAverage.IsEqualAverage = false;
                condition.AboveAverage.StdDev = 0; // standard deviation not used for simple above‑average

                // At this point the conditional formatting is defined, but any formulas that depend on
                // the formatting (e.g., if you had a formula that referenced a cell whose value changes
                // due to conditional formatting) need to be recalculated.

                // Recalculate all formulas in the workbook to ensure they reflect any changes.
                // This uses the Workbook.CalculateFormula() method (no parameters) which calculates
                // every formula in every worksheet.
                workbook.CalculateFormula();

                // Output the calculated results to the console
                Console.WriteLine("Sum of Sales (B6): " + cells["B6"].StringValue);
                Console.WriteLine("Average Sales (B7): " + cells["B7"].StringValue);

                // Save the workbook to a file so you can inspect the result
                string outputPath = "ConditionalFormattingRecalcDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
