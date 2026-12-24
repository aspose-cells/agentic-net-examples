using System;
using Aspose.Cells;

namespace AutoFilterExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data (including text that will be filtered)
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple iPhone");
                sheet.Cells["B2"].PutValue("Electronics");
                sheet.Cells["C2"].PutValue(699);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue("Food");
                sheet.Cells["C3"].PutValue(0.99);

                sheet.Cells["A4"].PutValue("Cherry Pie");
                sheet.Cells["B4"].PutValue("Food");
                sheet.Cells["C4"].PutValue(12.5);

                sheet.Cells["A5"].PutValue("Apple MacBook");
                sheet.Cells["B5"].PutValue("Electronics");
                sheet.Cells["C5"].PutValue(1299);

                // Enable AutoFilter for the range that contains the data (including header)
                sheet.AutoFilter.Range = "A1:C5";

                // Apply a filter that shows only rows where the "Product" column contains "Apple"
                // The asterisks (*) act as wildcards for a "contains" filter.
                sheet.AutoFilter.Filter(0, "*Apple*");

                // Save the workbook to verify the result
                string outFile = "AutoFilterWithCustomCriteria.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("Auto‑filter is enabled and the custom criteria (\"*Apple*\") has been applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}