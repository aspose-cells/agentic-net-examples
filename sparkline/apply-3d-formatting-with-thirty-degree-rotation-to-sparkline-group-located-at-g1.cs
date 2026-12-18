// Title: Create a horizontal line sparkline at G1 and demonstrate setting a 30‑degree rotation with Aspose.Cells for .NET (3D not available)
// Common Searches: aspnet cells add a horizontal line sparkline to cell G1 using C# | c# set sparkline rotation angle to 30 degrees with Aspose.Cells | how to specify sparkline group location G1 in Aspose.Cells | example of sparkline group creation and rotation in Aspose.Cells for .NET | aspnet cells sparkline 3d formatting support status
// Tags: Aspose.Cells sparkline group creation | Aspose.Cells sparkline rotation angle | Aspose.Cells horizontal line sparkline | Aspose.Cells XLSX sparkline example | Aspose.Cells 3D sparkline limitation

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace Sparkline3DExample
{
    // The example creates a new workbook, fills cells A1:A5 with sample data, adds a horizontal line sparkline group positioned at G1, and includes commented code showing how the ThreeD and RotationAngle properties could be used to achieve a 30‑degree rotated 3D view—though this feature is not supported in the current Aspose.Cells version. The workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate sample data for the sparkline
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].PutValue(15);
                sheet.Cells["A4"].PutValue(30);
                sheet.Cells["A5"].PutValue(25);

                // Define the location cell for the sparkline (G1) as a CellArea
                CellArea locationArea = CellArea.CreateCellArea("G1", "G1");

                // Add a horizontal line sparkline group
                // Parameters: type, dataRange, isVertical (false = horizontal), locationArea
                int groupIndex = sheet.SparklineGroups.Add(SparklineType.Line, "A1:A5", false, locationArea);
                SparklineGroup sparkGroup = sheet.SparklineGroups[groupIndex];

                // 3‑D formatting is not available in this version of Aspose.Cells.
                // If supported, you could enable it with:
                // sparkGroup.ThreeD = true;
                // sparkGroup.RotationAngle = 30;

                // Save the workbook
                string outputPath = "Sparkline3D_Output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sparkline group created at G1.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
