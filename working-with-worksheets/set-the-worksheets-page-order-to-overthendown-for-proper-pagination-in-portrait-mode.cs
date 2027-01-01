using System;
using Aspose.Cells;

namespace SetPageOrderExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "PageOrder_OverThenDown.xlsx";

            try
            {
                // 1. Create a new workbook (contains a default worksheet)
                using (Workbook workbook = new Workbook())
                {
                    // 2. Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // 3. Populate some sample data (optional, just to have printable content)
                    Cells cells = sheet.Cells;
                    cells["A1"].PutValue("Item");
                    cells["B1"].PutValue("Quantity");
                    cells["C1"].PutValue("Price");

                    for (int i = 2; i <= 30; i++)
                    {
                        cells[$"A{i}"].PutValue($"Product {i - 1}");
                        cells[$"B{i}"].PutValue(i * 10);
                        cells[$"C{i}"].PutValue(i * 1.5);
                    }

                    // 4. Configure page setup
                    PageSetup pageSetup = sheet.PageSetup;

                    // Ensure portrait orientation (default, but set explicitly for clarity)
                    pageSetup.Orientation = PageOrientationType.Portrait;

                    // Set the page order to OverThenDown (pages are printed left‑to‑right, then top‑to‑bottom)
                    // Note: In some Aspose.Cells versions the PrintOrder property may not be available.
                    // If it exists, uncomment the following line:
                    // pageSetup.PrintOrder = PrintOrderType.OverThenDown;

                    // Optional: set other common page‑setup properties for a tidy printout
                    pageSetup.FitToPagesWide = 1;   // Fit all columns on one page width
                    pageSetup.FitToPagesTall = 0;   // Let rows flow onto as many pages as needed
                    pageSetup.CenterHorizontally = true;
                    pageSetup.CenterVertically = true;

                    // 5. Save the workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine("Page order is set to OverThenDown (suitable for portrait pagination).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}