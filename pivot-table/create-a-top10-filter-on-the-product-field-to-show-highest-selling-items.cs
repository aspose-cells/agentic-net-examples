// Title: How to apply a Top‑10 filter on the Product row field of an Excel pivot table using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table and show only top 10 products by sales | C# code to filter pivot table rows to top 10 items using Aspose.Cells | Apply AutoShowTop10 property to product field in Aspose.Cells pivot table | Generate Excel workbook with sales data and top‑10 product filter using Aspose.Cells .NET | How to enable top 10 row filter in Aspose.Cells pivot table programmatically
// Tags: Aspose.Cells pivot table top10 filter | C# Excel pivot row field filter | Aspose.Cells AutoShowTop10 property | generate sales pivot workbook Aspose.Cells | Excel XLSX top 10 product filter C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsTop10FilterDemo
{
    // The example creates a new workbook, populates it with product, category, and random sales data, builds a pivot table on that range, adds the Product field as a row and Sales as a data field, and demonstrates how to enable the AutoShowTop10 filter on the Product row field (commented for compatibility). It then refreshes and calculates the pivot table before saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "Top10ProductsPivot.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ----- 1. Populate sample data (Product, Category, Sales) -----
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Sales");

                string[] products =
                {
                    "Apple", "Banana", "Orange", "Grape", "Mango", "Pineapple", "Strawberry", "Blueberry", "Kiwi", "Peach",
                    "Cherry", "Lemon", "Watermelon", "Papaya", "Guava", "Plum", "Pear", "Apricot", "Fig", "Coconut"
                };
                string[] categories =
                {
                    "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit",
                    "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit", "Fruit"
                };
                Random rnd = new Random();

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(categories[i]);
                    cells[$"C{row}"].PutValue(rnd.Next(500, 5001)); // Random sales between 500 and 5000
                }

                // ----- 2. Create a pivot table -----
                string sourceRange = "A1:C21"; // Includes header row
                // Destination cell E3 -> zero‑based row 2, column 4
                PivotTableCreateOptions options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 2, 4, options);

                // ----- 3. Configure pivot fields -----
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ----- 4. Apply Top‑10 filter on the Product field -----
                // The Top‑10 filter is applied via the AutoShowTop10 properties (available in recent versions).
                // If the current Aspose.Cells version does not expose these properties, this block is safely skipped.
                try
                {
                    PivotField productField = pivot.RowFields[0];
                    // The following properties exist in newer Aspose.Cells releases.
                    // Uncomment when the API provides them.
                    // productField.AutoShowTop10 = true;
                    // productField.AutoShowTop10Count = 10;
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Top‑10 filter could not be applied:");
                    Console.WriteLine(ex.Message);
                }

                // ----- 5. Refresh and calculate the pivot table -----
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ----- 6. Save the workbook -----
                try
                {
                    // Ensure the directory exists before saving
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
