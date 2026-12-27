using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerSettingsJsonDemo
{
    // DTO that represents the serializable slicer configuration
    public class SlicerSettings
    {
        public string Name { get; set; } = string.Empty;
        public string Caption { get; set; } = string.Empty;
        public int NumberOfColumns { get; set; }
        public string StyleType { get; set; } = string.Empty;
        public int TopPixel { get; set; }
        public int LeftPixel { get; set; }
        public int HeightPixel { get; set; }
        public int WidthPixel { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string workbookPath = "SlicerDemo.xlsx";
            string jsonPath = "slicerSettings.json";
            string reappliedWorkbookPath = "ReAppliedSlicerDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with a pivot table and a slicer
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue("Fruits");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue("Fruits");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(15);

                cells["A4"].PutValue("Vegetables");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(8);

                // Create a pivot table
                int pivotIdx = ws.PivotTables.Add("A1:C4", "E1", "PivotTable1");
                PivotTable pivot = ws.PivotTables[pivotIdx];
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Category
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Quantity
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a slicer linked to the "Category" field.
                int slicerIdx = ws.Slicers.Add(pivot, "G1", "Category");
                Slicer slicer = ws.Slicers[slicerIdx];

                // Configure slicer appearance
                slicer.Caption = "Select Category";
                slicer.NumberOfColumns = 2;
                slicer.StyleType = SlicerStyleType.SlicerStyleDark2;
                slicer.TopPixel = 50;
                slicer.LeftPixel = 300;
                slicer.HeightPixel = 150;
                slicer.WidthPixel = 200;

                // Save the initial workbook
                wb.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created workbook with slicer: {workbookPath}");

                // ------------------------------------------------------------
                // 2. Serialize slicer settings to JSON
                // ------------------------------------------------------------
                List<SlicerSettings> settingsList = new List<SlicerSettings>();
                foreach (Slicer s in ws.Slicers)
                {
                    settingsList.Add(new SlicerSettings
                    {
                        Name = s.Name,
                        Caption = s.Caption,
                        NumberOfColumns = s.NumberOfColumns,
                        StyleType = s.StyleType.ToString(),
                        TopPixel = s.TopPixel,
                        LeftPixel = s.LeftPixel,
                        HeightPixel = s.HeightPixel,
                        WidthPixel = s.WidthPixel
                    });
                }

                string json = JsonSerializer.Serialize(settingsList, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(jsonPath, json);
                Console.WriteLine($"Slicer settings serialized to JSON: {jsonPath}");
                Console.WriteLine(json);

                // ------------------------------------------------------------
                // 3. Modify slicer properties to demonstrate re‑application
                // ------------------------------------------------------------
                slicer.Caption = "Temporary Caption";
                slicer.NumberOfColumns = 1;
                slicer.StyleType = SlicerStyleType.SlicerStyleLight1;
                slicer.TopPixel = 10;
                slicer.LeftPixel = 10;
                slicer.HeightPixel = 100;
                slicer.WidthPixel = 100;

                // Save the workbook after modification (optional)
                wb.Save("ModifiedSlicerDemo.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Modified slicer properties and saved to ModifiedSlicerDemo.xlsx");

                // ------------------------------------------------------------
                // 4. Load JSON and re‑apply settings to the slicer
                // ------------------------------------------------------------
                if (File.Exists(jsonPath))
                {
                    try
                    {
                        string loadedJson = File.ReadAllText(jsonPath);
                        List<SlicerSettings> loadedSettings = JsonSerializer.Deserialize<List<SlicerSettings>>(loadedJson);

                        foreach (SlicerSettings ss in loadedSettings)
                        {
                            // Find slicer by name; if not found, skip
                            Slicer target = null;
                            foreach (Slicer s in ws.Slicers)
                            {
                                if (s.Name == ss.Name)
                                {
                                    target = s;
                                    break;
                                }
                            }

                            if (target == null)
                            {
                                Console.WriteLine($"Slicer with name '{ss.Name}' not found; skipping.");
                                continue;
                            }

                            // Apply stored settings
                            target.Caption = ss.Caption;
                            target.NumberOfColumns = ss.NumberOfColumns;
                            if (Enum.TryParse<SlicerStyleType>(ss.StyleType, out var style))
                            {
                                target.StyleType = style;
                            }
                            target.TopPixel = ss.TopPixel;
                            target.LeftPixel = ss.LeftPixel;
                            target.HeightPixel = ss.HeightPixel;
                            target.WidthPixel = ss.WidthPixel;
                        }

                        // Save the workbook after re‑applying settings
                        wb.Save(reappliedWorkbookPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Re‑applied slicer settings and saved to {reappliedWorkbookPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error during JSON deserialization or re‑application: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"JSON file '{jsonPath}' not found; cannot re‑apply slicer settings.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}