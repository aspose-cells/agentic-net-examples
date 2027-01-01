// Title: Add a row‑by‑row SUM formula to an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add SUM formula to each row in a range | how to loop through cells and set formulas with Aspose.Cells .NET | generate dynamic row formulas in Excel using Aspose.Cells C# | calculate and save workbook after inserting formulas with Aspose.Cells | macro‑like routine for inserting formulas in Aspose.Cells C# example
// Tags: row-wise SUM formula insertion Aspose.Cells | iterate worksheet range set formula C# | programmatic formula calculation Aspose.Cells | save Excel workbook with formulas .xlsx C# | populate worksheet data and add formulas Aspose.Cells

using System;
using Aspose.Cells;
using System.IO;

// The example creates a new workbook, fills columns A‑C with sample item data, then iterates over each data row to place a SUM formula in column D that adds the Qty and Price cells for that row. After inserting the formulas, it calculates all formulas in the workbook and saves the file as an .xlsx document.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Data";

            // Header row
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Qty");
            worksheet.Cells["C1"].PutValue("Price");
            worksheet.Cells["D1"].PutValue("Total"); // Column for SUM formulas

            // Sample data (rows 2‑6)
            string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
            double[] qty = { 5, 3, 8, 2, 6 };
            double[] price = { 1.2, 0.8, 2.5, 3.0, 1.5 };

            for (int i = 0; i < items.Length; i++)
            {
                int rowIndex = i + 1; // Excel row 2 is index 1
                worksheet.Cells[rowIndex, 0].PutValue(items[i]);   // Column A
                worksheet.Cells[rowIndex, 1].PutValue(qty[i]);     // Column B
                worksheet.Cells[rowIndex, 2].PutValue(price[i]);  // Column C
            }

            // Insert a SUM formula in column D for each data row
            int startRow = 1;                     // Row index for Excel row 2
            int endRow = items.Length;            // Row index for Excel row 6
            int sumColumnIndex = 3;               // Column D (zero‑based)

            for (int r = startRow; r <= endRow; r++)
            {
                // Formula: =SUM(B2:C2), =SUM(B3:C3), …
                string formula = $"=SUM(B{r + 1}:C{r + 1})";
                worksheet.Cells[r, sumColumnIndex].Formula = formula;
            }

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Save the workbook
            string outputPath = "MacroLikeSumRows.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
