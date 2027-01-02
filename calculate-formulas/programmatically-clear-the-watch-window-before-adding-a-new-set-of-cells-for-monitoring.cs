using System;
using Aspose.Cells;

namespace WatchWindowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook file (can be an existing file or a new one will be created)
            const string workbookPath = "WatchWindowDemo.xlsx";

            // Create a new workbook or load an existing one
            Workbook workbook = new Workbook();

            // Access the first worksheet (index 0)
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // ------------------------------------------------------------
            // 1. Clear any existing cell watches (the Watch Window)
            // ------------------------------------------------------------
            try
            {
                // The CellWatches property returns a CellWatchCollection.
                // It provides a Clear() method to remove all watches.
                sheet.CellWatches.Clear();
                Console.WriteLine("Watch Window cleared successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while clearing Watch Window: {ex.Message}");
                // If Clear() is not available, fall back to manual removal
                try
                {
                    for (int i = sheet.CellWatches.Count - 1; i >= 0; i--)
                    {
                        sheet.CellWatches.RemoveAt(i);
                    }
                    Console.WriteLine("Watch Window cleared manually.");
                }
                catch (Exception innerEx)
                {
                    Console.WriteLine($"Manual clear also failed: {innerEx.Message}");
                    // Continue – the rest of the demo will still run
                }
            }

            // ------------------------------------------------------------
            // 2. Add sample data to cells that we want to monitor
            // ------------------------------------------------------------
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);
            sheet.Cells["A4"].PutValue("Total");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Recalculate formulas so that the watch window shows up‑to‑date values
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 3. Add new cell watches for the cells we are interested in
            // ------------------------------------------------------------
            string[] cellsToWatch = { "A2", "B2", "A3", "B3", "B4" };
            foreach (string address in cellsToWatch)
            {
                int watchIndex = sheet.CellWatches.Add(address);
                CellWatch watch = sheet.CellWatches[watchIndex];
                Console.WriteLine($"Added watch - Index:{watchIndex}, Cell:{watch.CellName}, Row:{watch.Row}, Column:{watch.Column}");
            }

            // ------------------------------------------------------------
            // 4. Save the workbook (the watch information is stored in the file)
            // ------------------------------------------------------------
            try
            {
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'. Open it in Excel to see the Watch Window.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}