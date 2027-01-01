// Title: Merge cells A1:D1 and assign a SUM formula using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge range A1:D1 and set SUM formula | C# code to merge cells A1 through D1 and calculate total with Aspose.Cells | How to apply a formula to a merged cell using Aspose.Cells .NET | Create merged cells and evaluate formulas in an Aspose.Cells workbook C# | Set formula in merged cell after merging columns A to D Aspose.Cells example
// Tags: merge range A1:D1 Aspose.Cells API | set SUM formula in merged cell C# | calculate workbook formulas after merge Aspose.Cells | save workbook to XLSX using Aspose.Cells .NET | create and merge cell range Aspose.Cells example

using System;
using Aspose.Cells;

// The sample creates a new workbook, merges cells A1 through D1 on the first worksheet, assigns a SUM formula that adds the values in B1 and C1, forces formula calculation, outputs the result, and saves the file as MergedCellFormulaDemo.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data
            worksheet.Cells["B1"].PutValue(10);
            worksheet.Cells["C1"].PutValue(20);
            worksheet.Cells["D1"].PutValue(30); // optional extra data

            // Create a range that spans columns A to D in row 1
            // Use fully qualified type to avoid ambiguity with System.Range
            Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("A1", "D1");

            // Merge the cells in the range
            mergeRange.Merge();

            // Set a formula in the merged cell to calculate the total of B1:C1
            worksheet.Cells["A1"].Formula = "=SUM(B1:C1)";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Output the result of the merged cell to the console
            Console.WriteLine("Merged cell A1:D1 formula result: " + worksheet.Cells["A1"].StringValue);

            // Save the workbook to a file
            string outputPath = "MergedCellFormulaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
