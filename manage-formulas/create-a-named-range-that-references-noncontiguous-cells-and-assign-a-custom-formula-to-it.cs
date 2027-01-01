using System;
using Aspose.Cells;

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

            // Populate some non‑contiguous cells with data
            cells["A1"].PutValue(10);
            cells["C1"].PutValue(20);
            cells["E1"].PutValue(30);

            // Create a named range that references the non‑contiguous cells
            // The name will be "MySum" and its RefersTo will be a formula that sums the cells
            int nameIndex = workbook.Worksheets.Names.Add("MySum");
            Name mySumName = workbook.Worksheets.Names[nameIndex];

            // Set the RefersTo property to a formula that sums the three cells.
            // Note: The RefersTo string must start with an equal sign.
            mySumName.RefersTo = "=SUM(Sheet1!$A$1,$C$1,$E$1)";

            // Use the named range in a cell formula
            cells["B1"].Formula = "=MySum";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Output the result to the console
            Console.WriteLine("Values placed in non‑contiguous cells:");
            Console.WriteLine($"A1 = {cells["A1"].Value}");
            Console.WriteLine($"C1 = {cells["C1"].Value}");
            Console.WriteLine($"E1 = {cells["E1"].Value}");
            Console.WriteLine();
            Console.WriteLine($"Named range \"MySum\" refers to: {mySumName.RefersTo}");
            Console.WriteLine($"Result of formula in B1 (\"=MySum\"): {cells["B1"].Value}");

            // Save the workbook to verify the named range and formula visually
            string outputPath = "NamedRangeNonContiguous.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Any exception will be printed to the console – no failures are hidden.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}