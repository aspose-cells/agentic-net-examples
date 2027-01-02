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
            sheet.Name = "WatchDemo";

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A4"].PutValue("Total");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that B4 contains the result
            workbook.CalculateFormula();

            // Add cells to the Watch Window (CellWatches collection)
            int watchIdx1 = sheet.CellWatches.Add("B2"); // watch quantity of Apples
            CellWatch watch1 = sheet.CellWatches[watchIdx1];

            int watchIdx2 = sheet.CellWatches.Add("B4"); // watch total quantity
            CellWatch watch2 = sheet.CellWatches[watchIdx2];

            // Output watch information to the console for verification
            Console.WriteLine($"Watch added - Index: {watchIdx1}, Cell: {watch1.CellName}, Row: {watch1.Row}, Column: {watch1.Column}");
            Console.WriteLine($"Watch added - Index: {watchIdx2}, Cell: {watch2.CellName}, Row: {watch2.Row}, Column: {watch2.Column}");

            // Save the workbook to an Excel file
            string outputFile = "WatchWindowDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}