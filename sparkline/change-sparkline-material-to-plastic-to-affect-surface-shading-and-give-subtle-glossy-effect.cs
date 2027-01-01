// Title: Why Aspose.Cells for .NET cannot set sparkline material to Plastic for a glossy effect
// Common Searches: Aspose.Cells C# set sparkline material to plastic | how to change sparkline surface shading in Aspose.Cells .NET | is there a material property for sparkline groups in Aspose.Cells | Aspose.Cells sparkline glossy appearance not supported | cannot customize sparkline visual style with Aspose.Cells C#
// Tags: Aspose.Cells sparkline material limitation | C# sparkline visual style customization Aspose.Cells | Aspose.Cells set sparkline shading | sparkline group appearance control Aspose.Cells .NET | unsupported plastic material for sparkline Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineMaterialDemo
{
    // The example creates a workbook, adds a line sparkline group, and attempts to apply a 'Plastic' material for glossy shading. It documents that Aspose.Cells for .NET does not expose a material property for sparkline groups, so the material cannot be set before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the sparkline
                sheet.Cells["A1"].PutValue(5);
                sheet.Cells["B1"].PutValue(2);
                sheet.Cells["C1"].PutValue(1);
                sheet.Cells["D1"].PutValue(3);
                sheet.Cells["A2"].PutValue(7);
                sheet.Cells["B2"].PutValue(4);
                sheet.Cells["C2"].PutValue(6);
                sheet.Cells["D2"].PutValue(2);

                // Define the cell area where the sparkline will be placed (column E rows 1‑2)
                CellArea sparklineArea = new CellArea
                {
                    StartRow = 0,   // Row 1 (zero‑based)
                    EndRow = 1,     // Row 2
                    StartColumn = 4, // Column E (zero‑based)
                    EndColumn = 4
                };

                // Add a line sparkline group that uses data from A1:D2
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A1:D2",
                    false,          // Plot by rows (false = by columns)
                    sparklineArea);

                // Retrieve the created SparklineGroup
                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // NOTE: Aspose.Cells does not expose a material property for sparkline groups.
                // The original intention to set a 'Plastic' material cannot be applied via the current API.

                // Save the workbook
                string outputPath = "SparklineMaterialPlastic.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
