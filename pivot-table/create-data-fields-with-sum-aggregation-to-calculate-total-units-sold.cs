// Title: Create an Excel table with a SUM total row for Units Sold using Aspose.Cells for .NET (C#)
// Common Searches: how to add a sum total row to a ListObject in Aspose.Cells C# | Aspose.Cells C# calculate total units sold in an Excel table | set table totals row and formula with Aspose.Cells for .NET | generate Excel workbook with product sales and sum aggregation using Aspose.Cells | C# Aspose.Cells example for adding a totals row to a table
// Tags: Aspose.Cells ListObject totals row | C# Excel table aggregation Aspose.Cells | Aspose.Cells column sum formula | Excel table totals row .NET | Aspose.Cells workbook save with totals

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsSumAggregationDemo
{
    // The sample creates a new workbook, fills it with product names and units sold, defines a ListObject (Excel table) over the data range, enables the table's totals row, inserts a "Total" label and a SUM formula for the Units Sold column, recalculates formulas, prints the computed total to the console, and saves the file as UnitsSoldTotalDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define headers
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Units Sold");

                // Sample data
                string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] unitsSold = { 120, 85, 60, 45, 30 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(unitsSold[i]);
                }

                // Determine the range that contains the data (including headers)
                int totalRows = products.Length + 1; // +1 for header row

                // Add a ListObject (Excel Table) over the data range; the table has headers
                string sourceRange = $"A1:B{totalRows}";
                int listObjectIndex = worksheet.ListObjects.Add("SalesTable", sourceRange, true);
                ListObject listObject = worksheet.ListObjects[listObjectIndex];

                // Show the total row at the bottom of the table
                listObject.ShowTotals = true;

                // Manually set total row label and formula (fallback for older API versions)
                int totalRowIndex = totalRows; // zero‑based index of the total row
                cells[totalRowIndex, 0].PutValue("Total");
                cells[totalRowIndex, 1].Formula = $"=SUM(B2:B{totalRows})";

                // Recalculate formulas (the total row uses an internal formula)
                workbook.CalculateFormula();

                // Output the calculated total to the console for verification
                Console.WriteLine("Calculated Total Units Sold: " + cells[totalRowIndex, 1].StringValue);

                // Save the workbook
                string outputPath = "UnitsSoldTotalDemo.xlsx";
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
