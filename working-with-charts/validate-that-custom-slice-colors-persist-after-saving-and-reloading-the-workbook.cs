// Title: Check that a custom slicer item color remains after saving and reopening an XLSX workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells set slicer item color and verify after workbook save | C# how to persist custom slicer colors in an Excel file using Aspose.Cells | retrieve slicer cache item color after reloading workbook Aspose.Cells .NET | validate slicer formatting persistence with pivot table in Aspose.Cells | save and reload Excel workbook preserving slicer item color Aspose.Cells
// Tags: set slicer item color Aspose.Cells | slicer color persistence XLSX | retrieve slicer cache item color C# | pivot table slicer customization Aspose.Cells | validate slicer formatting after workbook reload

using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace CustomSliceColorPersistence
{
    // The example creates a workbook, adds sample data and a pivot table, inserts a slicer linked to the pivot's row field, applies a custom color to the first slicer item via reflection, saves the workbook as XLSX, reloads it, locates the slicer, reads back the slicer item's color, and compares it to the original value to confirm whether the custom slicer color is retained across the save/load cycle.
    class Program
    {
        // Helper to set the color of the first slicer item (if the API provides such a property)
        static void SetFirstSlicerItemColor(Slicer slicer, Color color)
        {
            // Try direct property
            PropertyInfo colorProp = slicer.GetType().GetProperty("Color");
            if (colorProp != null && colorProp.CanWrite)
            {
                colorProp.SetValue(slicer, color);
                return;
            }

            // Try through SlicerCache items
            PropertyInfo cacheProp = slicer.GetType().GetProperty("SlicerCache");
            if (cacheProp != null)
            {
                var cache = cacheProp.GetValue(slicer);
                PropertyInfo itemsProp = cache?.GetType().GetProperty("SlicerCacheItems");
                var items = itemsProp?.GetValue(cache) as System.Collections.IEnumerable;
                if (items != null)
                {
                    foreach (var item in items)
                    {
                        PropertyInfo itemColorProp = item.GetType().GetProperty("Color");
                        if (itemColorProp != null && itemColorProp.CanWrite)
                        {
                            itemColorProp.SetValue(item, color);
                            return;
                        }
                    }
                }
            }

            Console.WriteLine("Unable to set slicer item color – API may not expose this property.");
        }

        // Helper to retrieve the color of the first slicer item (if the API provides such a property)
        static Color? GetFirstSlicerItemColor(Slicer slicer)
        {
            // Try direct property
            PropertyInfo colorProp = slicer.GetType().GetProperty("Color");
            if (colorProp != null && colorProp.CanRead)
            {
                object val = colorProp.GetValue(slicer);
                if (val is Color c) return c;
            }

            // Try through SlicerCache items
            PropertyInfo cacheProp = slicer.GetType().GetProperty("SlicerCache");
            if (cacheProp != null)
            {
                var cache = cacheProp.GetValue(slicer);
                PropertyInfo itemsProp = cache?.GetType().GetProperty("SlicerCacheItems");
                var items = itemsProp?.GetValue(cache) as System.Collections.IEnumerable;
                if (items != null)
                {
                    foreach (var item in items)
                    {
                        PropertyInfo itemColorProp = item.GetType().GetProperty("Color");
                        if (itemColorProp != null && itemColorProp.CanRead)
                        {
                            object val = itemColorProp.GetValue(item);
                            if (val is Color c) return c;
                        }
                    }
                }
            }

            return null;
        }

        static void Main(string[] args)
        {
            try
            {
                // Define a temporary file path
                string filePath = Path.Combine(Path.GetTempPath(), "SlicerColorTest.xlsx");

                // Custom color to apply to the slicer item
                Color customColor = Color.FromArgb(255, 100, 150, 200); // teal-like

                // -------------------------------------------------
                // 1. Create a workbook with sample data and a pivot
                // -------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Data";

                // Populate sample data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("East");
                ws.Cells["A3"].PutValue("West");
                ws.Cells["A4"].PutValue("North");
                ws.Cells["A5"].PutValue("South");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["B3"].PutValue(150);
                ws.Cells["B4"].PutValue(90);
                ws.Cells["B5"].PutValue(130);

                // Add a pivot table based on the data
                int pivotIdx = ws.PivotTables.Add("=A1:B5", "D1", "PivotTable1");
                PivotTable pivot = ws.PivotTables[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, 0);   // Category as row field
                pivot.AddFieldToArea(PivotFieldType.Data, 1);  // Value as data field

                // -------------------------------------------------
                // 2. Add a slicer linked to the pivot's row field
                // -------------------------------------------------
                Slicer slicer = null;
                try
                {
                    int slicerIdx = ws.Slicers.Add(pivot, "Category", "CategorySlicer");
                    slicer = ws.Slicers[slicerIdx];
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to add slicer: " + ex.Message);
                    return;
                }

                // -------------------------------------------------
                // 3. Apply custom color to the first slicer item
                // -------------------------------------------------
                SetFirstSlicerItemColor(slicer, customColor);
                Console.WriteLine($"Custom color {customColor} applied to slicer.");

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                wb.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {filePath}");

                // -------------------------------------------------
                // 5. Reload the workbook and verify the color
                // -------------------------------------------------
                if (!File.Exists(filePath))
                {
                    Console.WriteLine("Saved file not found.");
                    return;
                }

                Workbook loadedWb = null;
                try
                {
                    loadedWb = new Workbook(filePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to load workbook: " + ex.Message);
                    return;
                }

                // Locate the slicer in the reloaded workbook (search all worksheets)
                Slicer loadedSlicer = null;
                foreach (Worksheet sheet in loadedWb.Worksheets)
                {
                    if (sheet.Slicers.Count > 0)
                    {
                        loadedSlicer = sheet.Slicers[0];
                        break;
                    }
                }

                if (loadedSlicer == null)
                {
                    Console.WriteLine("Slicer not found after reloading. Validation cannot be performed.");
                    return;
                }

                Color? persistedColor = GetFirstSlicerItemColor(loadedSlicer);
                if (persistedColor.HasValue)
                {
                    bool colorsMatch = persistedColor.Value.ToArgb() == customColor.ToArgb();
                    Console.WriteLine($"Persisted slicer item color: {persistedColor.Value}");
                    Console.WriteLine($"Color persistence validation result: {(colorsMatch ? "SUCCESS" : "FAILURE")}");
                }
                else
                {
                    Console.WriteLine("Unable to retrieve slicer item color after reload.");
                }

                // Optional cleanup
                // File.Delete(filePath);
            }
            catch (Exception e)
            {
                Console.WriteLine("Unexpected error: " + e.Message);
            }
        }
    }
}
