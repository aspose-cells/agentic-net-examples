// Title: Apply SlicerStyleLight1 to a pivot table slicer and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set slicer style to Light1 for a pivot table | How to apply built‑in SlicerStyleLight1 to a slicer and export workbook in .NET | Aspose.Cells example for styling slicer with Light1 and saving the Excel file | Change slicer appearance using SlicerStyleLight1 in C# with Aspose.Cells | Save Excel workbook after applying Light1 style to a slicer using Aspose.Cells
// Tags: apply slicer style Light1 Aspose.Cells | set slicer StyleType C# Aspose.Cells | pivot table slicer formatting Aspose.Cells | save workbook after slicer styling Aspose.Cells | adjust slicer pixel size Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerStyleDemo
{
    // The sample creates a workbook, adds sample data, builds a pivot table, inserts a slicer linked to the 'Category' field, sets the slicer's StyleType to SlicerStyleLight1, adjusts its pixel dimensions, and saves the file as 'SlicerStyleLight1Demo.xlsx' using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting workbook will be saved
                string outputPath = "SlicerStyleLight1Demo.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for a pivot table
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quantity");

                sheet.Cells["A2"].PutValue("Fruits");
                sheet.Cells["B2"].PutValue("Apple");
                sheet.Cells["C2"].PutValue(10);

                sheet.Cells["A3"].PutValue("Fruits");
                sheet.Cells["B3"].PutValue("Banana");
                sheet.Cells["C3"].PutValue(15);

                sheet.Cells["A4"].PutValue("Vegetables");
                sheet.Cells["B4"].PutValue("Carrot");
                sheet.Cells["C4"].PutValue(20);

                // Define the source range for the pivot table
                string sourceRange = "A1:C4";

                // Add a pivot table (destination cell E5 – zero‑based row 4, column 4)
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 4, 4, ptOptions);

                // Configure the pivot table: Category as row field, Product as data field (count)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Data, "Product");

                // Refresh and calculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Add a slicer linked to the "Category" field of the pivot table
                int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Apply the built‑in Light1 style
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;

                // Adjust slicer size/position using pixel‑based properties
                slicer.TopPixel = 100;      // points from the top
                slicer.LeftPixel = 400;     // points from the left
                slicer.WidthPixel = 150;    // width in points
                slicer.HeightPixel = 120;   // height in points

                // Save the workbook with the styled slicer
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
