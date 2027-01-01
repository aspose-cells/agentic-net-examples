using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Charts;

namespace AsposeCellsGroupLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Add a picture (from an in‑memory PNG) to the sheet
                // -------------------------------------------------
                // A 1×1 pixel transparent PNG (base64 encoded)
                const string pngBase64 =
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK2cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(pngBase64);

                Shape pictureShape;
                using (MemoryStream ms = new MemoryStream(pngBytes))
                {
                    // Add picture to the worksheet (rows 1‑5, columns 1‑5)
                    pictureShape = sheet.Shapes.AddPicture(0, 0, 5, 5, ms);
                }

                pictureShape.Name = "DemoPicture";

                // -------------------------------------------------
                // 2. Add a simple column chart to the sheet
                // -------------------------------------------------
                // Populate data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // Add the chart (rows 7‑20, columns 1‑5)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // The chart appears as a shape in the Shapes collection.
                Shape chartShape = sheet.Shapes[chartIndex];
                chartShape.Name = "DemoChart";

                // -------------------------------------------------
                // 3. Group the picture and the chart
                // -------------------------------------------------
                Shape[] shapesToGroup = { pictureShape, chartShape };
                GroupShape groupShape = sheet.Shapes.Group(shapesToGroup);
                groupShape.Name = "PictureChartGroup";

                // -------------------------------------------------
                // 4. Lock the group and protect the worksheet objects
                // -------------------------------------------------
                // Lock the group (prevent editing/ungrouping)
                groupShape.IsLocked = true;

                // Protect the worksheet for objects (this enforces the lock)
                sheet.Protect(ProtectionType.Objects);

                // -------------------------------------------------
                // 5. Attempt to ungroup the locked group (should fail)
                // -------------------------------------------------
                try
                {
                    // Ungrouping a locked group throws an exception
                    sheet.Shapes.Ungroup(groupShape);
                    Console.WriteLine("Ungroup succeeded unexpectedly.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Ungroup attempt failed as expected: " + ex.Message);
                }

                // -------------------------------------------------
                // 6. Save the workbook to verify the result
                // -------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "GroupLockDemo.xlsx");
                string outputDir = Path.GetDirectoryName(outputPath) ?? Environment.CurrentDirectory;

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine("Workbook saved to: " + outputPath);
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save workbook: " + saveEx.Message);
                }
            }
            catch (Exception e)
            {
                Console.WriteLine("An unexpected error occurred: " + e.Message);
            }
        }
    }
}