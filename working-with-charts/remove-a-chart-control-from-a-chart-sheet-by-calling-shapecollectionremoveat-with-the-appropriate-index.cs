// Title: Removing a ChartShape from a worksheet’s ShapeCollection with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove chart shape from worksheet | ShapeCollection.RemoveAt example for deleting chart control in .NET | How to delete a chart object on an Excel sheet using Aspose.Cells API | C# code to programmatically remove a ChartShape from an Aspose.Cells workbook | Remove chart control from worksheet shapes collection Aspose.Cells
// Tags: Aspose.Cells ShapeCollection.RemoveAt chart shape | C# delete chart control worksheet Aspose.Cells | remove ChartShape from Excel workbook .NET | Aspose.Cells chart shape removal example | Excel chart object deletion using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace RemoveChartControlFromChartSheet
{
    // The sample creates a new workbook, adds a column chart to the first worksheet, accesses the worksheet's ShapeCollection, verifies the first shape is a ChartShape, removes it with ShapeCollection.RemoveAt(0), and saves the file as 'ChartSheetRemoveChartControl.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ChartSheetRemoveChartControl.xlsx";

            try
            {
                // 1. Create a new workbook (contains a default worksheet)
                Workbook workbook = new Workbook();

                // 2. Use the first worksheet and add a chart to it
                Worksheet worksheet = workbook.Worksheets[0];
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // 3. The chart is represented as a ChartShape inside the worksheet's ShapeCollection
                ShapeCollection shapes = worksheet.Shapes;

                Console.WriteLine($"Initial shape count on worksheet: {shapes.Count}");

                // 4. Verify that the first shape is a ChartShape
                if (shapes.Count > 0 && shapes[0] is ChartShape)
                {
                    Console.WriteLine("ChartShape found at index 0. Proceeding to remove it.");
                }
                else
                {
                    Console.WriteLine("No ChartShape found at index 0. The shape collection may be empty or contain unexpected items.");
                }

                // 5. Remove the chart control (the chart shape) using RemoveAt
                if (shapes.Count > 0)
                {
                    try
                    {
                        shapes.RemoveAt(0);
                        Console.WriteLine($"Shape count after removal: {shapes.Count}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error removing shape: {ex.Message}");
                    }
                }

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
