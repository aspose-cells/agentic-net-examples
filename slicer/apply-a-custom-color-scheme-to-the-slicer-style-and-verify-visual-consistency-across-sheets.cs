// Title: How to set a dark slicer style on a pivot table and ensure the style persists after copying worksheets using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set slicer style to dark theme for pivot table | Verify slicer style consistency after worksheet duplication in Aspose.Cells | C# example applying custom color scheme to slicer and checking across sheets | Copy worksheet with slicer and preserve slicer formatting using Aspose.Cells | Compare slicer StyleType values on original and copied sheet in .NET
// Tags: Aspose.Cells slicer dark style C# | pivot table slicer formatting Aspose.Cells | worksheet copy preserve slicer style | compare slicer StyleType Aspose.Cells | C# set slicer StyleType to SlicerStyleDark2

using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerCustomColorSchemeDemo
{
    // The sample creates a workbook, adds sample data, builds a pivot table, inserts a slicer linked to the Category field, applies the built‑in dark slicer style, duplicates the worksheet (including the slicer), retrieves the copied slicer, compares the StyleType of both slicers to confirm they match, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output workbook
                string outputPath = "SlicerCustomColorSchemeDemo.xlsx";

                // -------------------------------------------------------------
                // 1. Create a new workbook and add sample data to the first sheet
                // -------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "DataSheet";

                // Populate sample data (Category / Product / Quantity)
                sheet1.Cells["A1"].PutValue("Category");
                sheet1.Cells["B1"].PutValue("Product");
                sheet1.Cells["C1"].PutValue("Quantity");

                sheet1.Cells["A2"].PutValue("Fruits");
                sheet1.Cells["B2"].PutValue("Apple");
                sheet1.Cells["C2"].PutValue(10);

                sheet1.Cells["A3"].PutValue("Fruits");
                sheet1.Cells["B3"].PutValue("Banana");
                sheet1.Cells["C3"].PutValue(15);

                sheet1.Cells["A4"].PutValue("Vegetables");
                sheet1.Cells["B4"].PutValue("Carrot");
                sheet1.Cells["C4"].PutValue(20);

                sheet1.Cells["A5"].PutValue("Vegetables");
                sheet1.Cells["B5"].PutValue("Tomato");
                sheet1.Cells["C5"].PutValue(12);

                // -------------------------------------------------------------
                // 2. Create a pivot table based on the sample data in Sheet1
                // -------------------------------------------------------------
                // Destination range for the pivot table
                string pivotDestination = "E3";
                // Source range (including headers)
                string sourceRange = "A1:C5";

                // Using the obsolete overload is acceptable; it still works.
                int pivotIndex = sheet1.PivotTables.Add(sourceRange, pivotDestination, "SalesPivot");
                PivotTable pivot = sheet1.PivotTables[pivotIndex];

                // Add fields: Category as row, Product as column, Quantity as data
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh pivot cache and calculate data (new API)
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -------------------------------------------------------------
                // 3. Add a slicer linked to the pivot table (Category field)
                // -------------------------------------------------------------
                // Position of the slicer (top-left cell)
                string slicerPosition = "G1";

                int slicerIndex = sheet1.Slicers.Add(pivot, "Category", slicerPosition);
                Slicer slicer1 = sheet1.Slicers[slicerIndex];

                // Apply a built‑in dark style
                slicer1.StyleType = SlicerStyleType.SlicerStyleDark2;

                // Additional visual tweaks (optional)
                slicer1.Caption = "Category Filter";
                slicer1.NumberOfColumns = 1;

                // Use Shape properties instead of obsolete Width/Height/TopPixel/LeftPixel
                slicer1.Shape.WidthPt = 200;
                slicer1.Shape.HeightPt = 120;
                slicer1.Shape.Top = 20;
                slicer1.Shape.Left = 20;

                // -------------------------------------------------------------
                // 4. Duplicate the worksheet to create a second sheet with the same slicer style
                // -------------------------------------------------------------
                int copiedSheetIndex = workbook.Worksheets.AddCopy(sheet1.Index);
                Worksheet sheet2 = workbook.Worksheets[copiedSheetIndex];
                sheet2.Name = "CopySheet";

                // The slicer is also copied. Retrieve it to confirm the style.
                Slicer slicer2 = sheet2.Slicers[0];

                // -------------------------------------------------------------
                // 5. Verify that both slicers share the same StyleType
                // -------------------------------------------------------------
                bool stylesMatch = slicer1.StyleType == slicer2.StyleType;

                Console.WriteLine("Slicer on Sheet1 StyleType : " + slicer1.StyleType);
                Console.WriteLine("Slicer on Sheet2 StyleType : " + slicer2.StyleType);
                Console.WriteLine("Visual consistency across sheets : " + (stylesMatch ? "PASS" : "FAIL"));

                // -------------------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");

                // -------------------------------------------------------------
                // 7. (Optional) Open the file automatically for quick visual check
                // -------------------------------------------------------------
                try
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = outputPath,
                        UseShellExecute = true
                    });
                }
                catch
                {
                    // Ignored – not all environments support Process.Start
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
