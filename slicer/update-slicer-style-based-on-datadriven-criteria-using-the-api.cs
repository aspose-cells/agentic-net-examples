// Title: Programmatically change Excel slicer style based on total sales threshold using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set slicer style after calculating pivot totals | how to apply dark slicer style in Excel with Aspose.Cells when sales exceed threshold | C# code to change slicer appearance based on data values using Aspose.Cells | update slicer style dynamically in an Aspose.Cells workbook C# example | conditional formatting of slicer style with Aspose.Cells .NET
// Tags: set slicer style Aspose.Cells C# | conditional slicer formatting .NET | pivot table slicer style update using Aspose | apply SlicerStyleType based on calculated total | Excel workbook slicer appearance change C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerStyleUpdater
{
    // The example creates a workbook, populates it with sample sales data, builds a pivot table on the Category field, adds a slicer linked to that pivot, calculates the total sales, and then sets the slicer's StyleType to a dark or light preset depending on whether the total exceeds a defined threshold, finally saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path (in the same folder as the executable)
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "SlicerStyleUpdated.xlsx");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data (Category, Product, Sales)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Sales");

                sheet.Cells["A2"].PutValue("Fruits");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(1200);

                sheet.Cells["A3"].PutValue("Fruits");
                sheet.Cells["B3"].PutValue("Banana");
                sheet.Cells["C3"].PutValue(800);

                sheet.Cells["A4"].PutValue("Vegetables");
                sheet.Cells["B4"].PutValue("Carrot");
                sheet.Cells["C4"].PutValue(600);

                sheet.Cells["A5"].PutValue("Vegetables");
                sheet.Cells["B5"].PutValue("Broccoli");
                sheet.Cells["C5"].PutValue(400);

                // 3. Create a pivot table based on the data range A1:C5
                // Destination cell for the pivot table is E1
                int pivotIndex = sheet.PivotTables.Add("A1:C5", "E1", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields: Category as Row, Sales as Data (Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh and calculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // 4. Add a slicer linked to the pivot table for the "Category" field
                // Destination cell for the slicer must be a valid cell address (e.g., "G1")
                int slicerIndex = sheet.Slicers.Add(pivot, "G1", "Category");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Configure slicer appearance
                slicer.Caption = "Select Category";
                slicer.TopPixel = 20;
                slicer.LeftPixel = 400;
                slicer.WidthPixel = 150;
                slicer.HeightPixel = 100;
                slicer.NumberOfColumns = 1;

                // 5. Calculate total sales amount
                double totalSales = 0;
                for (int row = 1; row <= 4; row++) // rows 2‑5 (zero‑based index)
                {
                    object val = sheet.Cells[row, 2].Value; // column C (index 2)
                    if (val is double d)
                        totalSales += d;
                    else if (val is int i)
                        totalSales += i;
                }

                Console.WriteLine($"Total Sales = {totalSales}");

                // 6. Update slicer style based on the total sales threshold
                const double threshold = 2500.0;
                if (totalSales > threshold)
                {
                    // High sales – use a dark style to draw attention
                    slicer.StyleType = SlicerStyleType.SlicerStyleDark2;
                    Console.WriteLine("Total sales exceed threshold. Applied dark slicer style.");
                }
                else
                {
                    // Low/normal sales – use a light style
                    slicer.StyleType = SlicerStyleType.SlicerStyleLight1;
                    Console.WriteLine("Total sales within threshold. Applied light slicer style.");
                }

                // 7. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.Error.WriteLine("An error occurred while updating slicer style:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}
