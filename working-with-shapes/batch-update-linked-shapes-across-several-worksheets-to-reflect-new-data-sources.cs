using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Charts;
using System;
using System.Collections.Generic;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists before loading
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Map each worksheet to its new data source range (example values)
            var newDataSources = new Dictionary<string, string>()
            {
                { "Sheet1", "A1:B10" },
                { "Sheet2", "C5:D15" },
                // Add additional mappings as needed
            };

            // Iterate through all worksheets in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Skip worksheets that don't have a new data source defined
                if (!newDataSources.TryGetValue(sheet.Name, out string newRange))
                    continue;

                // Update linked shapes (e.g., text boxes linked to cells)
                foreach (Shape shape in sheet.Shapes)
                {
                    try
                    {
                        // Attempt to set the linked cell for any shape that supports it
                        string firstCell = newRange.Split(':')[0];
                        shape.LinkedCell = $"{sheet.Name}!{firstCell}";
                    }
                    catch (Exception ex)
                    {
                        // Ignore shapes that do not support linking to cells
                        Console.WriteLine($"Shape \"{shape.Name}\" could not be linked: {ex.Message}");
                    }
                }

                // Update chart series to use the new data source range
                foreach (Chart chart in sheet.Charts)
                {
                    foreach (Series series in chart.NSeries)
                    {
                        try
                        {
                            // Use dynamic to set the Formula property if it exists at runtime
                            ((dynamic)series).Formula = $"{sheet.Name}!{newRange}";
                        }
                        catch (Exception ex)
                        {
                            // If the Formula property is unavailable, skip updating this series
                            Console.WriteLine($"Series in chart \"{chart.Title?.Text}\" could not be updated: {ex.Message}");
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}