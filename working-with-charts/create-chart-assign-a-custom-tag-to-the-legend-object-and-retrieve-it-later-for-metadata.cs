// Title: How to assign and persist a custom tag on a chart legend using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add custom metadata to chart legend and save in Excel | store legend tag in Excel workbook with Aspose.Cells custom document properties | retrieve chart legend custom tag after reopening workbook using Aspose.Cells | example of using an in‑memory dictionary for chart legend metadata in Aspose.Cells | persist chart legend information across saves with Aspose.Cells .NET
// Tags: chart legend tag persistence Aspose.Cells | Excel custom document properties for chart data C# | Aspose.Cells in‑memory dictionary for legend metadata | C# example storing chart legend information | Aspose.Cells chart legend custom property

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendTagDemo
{
    // The sample creates a workbook, adds a column chart, assigns a custom tag to the legend via an in‑memory dictionary, demonstrates that the tag is not saved automatically, then persists the same tag using a custom document property, saves the file, reloads it, and retrieves the stored legend metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Data
                cells["A2"].PutValue("A");
                cells["A3"].PutValue("B");
                cells["A4"].PutValue("C");

                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);

                // -----------------------------------------------------------------
                // 2. Add a column chart and bind it to the data range
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the series data (values) and category (X‑axis) data
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Optional: give the series a name that will appear in the legend
                chart.NSeries[0].Name = "Sample Series";

                // -----------------------------------------------------------------
                // 3. Store a custom tag for the legend using an in‑memory dictionary
                // -----------------------------------------------------------------
                string customTag = "LegendTag_2026_12_03";
                var chartTags = new Dictionary<string, string>();
                chartTags["LegendTag"] = customTag; // not persisted, just for demo

                // Visual settings for the legend
                Legend legend = chart.Legend;
                legend.Position = LegendPositionType.Bottom;
                legend.IsAutomaticSize = true;

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string filePath = "ChartWithLegendTag.xlsx";
                workbook.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(filePath)}'.");

                // -----------------------------------------------------------------
                // 5. Retrieve the custom tag from the in‑memory dictionary (same instance)
                // -----------------------------------------------------------------
                if (chartTags.TryGetValue("LegendTag", out string retrievedTag))
                {
                    Console.WriteLine($"Retrieved tag from legend (same instance): {retrievedTag}");
                }
                else
                {
                    Console.WriteLine("Tag not found in in‑memory dictionary.");
                }

                // -----------------------------------------------------------------
                // 6. Demonstrate that the tag is not automatically persisted:
                //    Load the workbook again and try to read the tag.
                // -----------------------------------------------------------------
                if (File.Exists(filePath))
                {
                    Workbook loadedWb = new Workbook(filePath);
                    Chart loadedChart = loadedWb.Worksheets[0].Charts[chartIndex];
                    // No in‑memory dictionary exists for the loaded chart, so the tag is unavailable.
                    Console.WriteLine("Tag after reloading workbook: null (not persisted)");
                }
                else
                {
                    Console.WriteLine($"File '{filePath}' not found for reload.");
                }

                // -----------------------------------------------------------------
                // 7. Store metadata in a custom document property for persistence
                // -----------------------------------------------------------------
                string metaKey = "LegendCustomTag";

                // Add or update a custom document property (these are persisted)
                if (workbook.CustomDocumentProperties[metaKey] != null)
                {
                    workbook.CustomDocumentProperties[metaKey].Value = customTag;
                }
                else
                {
                    workbook.CustomDocumentProperties.Add(metaKey, customTag);
                }

                string metaFile = "ChartWithLegendTag_WithMetadata.xlsx";
                workbook.Save(metaFile, SaveFormat.Xlsx);
                Console.WriteLine("Metadata stored in custom document property and workbook saved again.");

                // Verify metadata retrieval
                if (File.Exists(metaFile))
                {
                    Workbook metaWb = new Workbook(metaFile);
                    var storedProp = metaWb.CustomDocumentProperties[metaKey];
                    string storedMeta = storedProp?.Value?.ToString();
                    Console.WriteLine($"Stored metadata retrieved from custom document properties: {storedMeta}");
                }
                else
                {
                    Console.WriteLine($"File '{metaFile}' not found for metadata verification.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
