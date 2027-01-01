// Title: Add a running total column with SUM formulas to each row of a financial worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# insert cumulative SUM formula in each row | how to create running total column in Excel programmatically with Aspose.Cells | C# loop to add SUM($B$2:Brow) formula for financial sheet using Aspose | calculate running totals in a workbook with Aspose.Cells and CalculateFormula | generate dynamic range for SUM formula in Aspose.Cells C# example
// Tags: running total formula insertion Aspose.Cells | cumulative SUM column C# Aspose.Cells | financial worksheet data population Aspose.Cells | dynamic SUM range generation Aspose.Cells | calculate workbook formulas Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, adds headers, fills dates and amounts, then loops through each data row to place a SUM formula in column C that computes the cumulative total up to that row, evaluates all formulas, and saves the file as FinancialRunningTotal.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample financial data
            // Header
            cells["A1"].PutValue("Date");
            cells["B1"].PutValue("Amount");
            cells["C1"].PutValue("Running Total");

            // Sample rows (you can replace this with loading an existing file)
            DateTime startDate = new DateTime(2023, 1, 1);
            double[] amounts = { 1200.50, 850.75, 430.00, 1025.30, 760.20 };

            for (int i = 0; i < amounts.Length; i++)
            {
                int row = i + 1; // zero‑based index; row 1 is the second row in the sheet
                cells[row, 0].PutValue(startDate.AddDays(i)); // Column A – Date
                cells[row, 1].PutValue(amounts[i]);           // Column B – Amount
            }

            // Determine the last row that contains data
            int lastDataRow = cells.MaxDataRow; // zero‑based index of the last row with data

            // Insert running total formula in column C for each data row
            // Formula: =SUM($B$2:B{currentRow})
            for (int row = 1; row <= lastDataRow; row++)
            {
                // Build the A1‑style range for the SUM function
                // $B$2 is absolute; B{row+1} is relative to the current row (row index + 1 because rows are 0‑based)
                string formula = $"=SUM($B$2:B{row + 1})";
                cells[row, 2].Formula = formula;
            }

            // Calculate all formulas so that the running totals are materialized
            workbook.CalculateFormula();

            // Save the workbook
            string outputPath = "FinancialRunningTotal.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
