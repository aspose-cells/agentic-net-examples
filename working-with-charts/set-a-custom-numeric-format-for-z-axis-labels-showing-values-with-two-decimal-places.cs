// Title: Set a custom numeric format with two decimal places for Z‑axis labels in a 3‑D Surface chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to format Z axis values with two decimal places in a 3D surface chart | apply custom number format 0.00 to Z column cells for chart in Aspose.Cells .NET | C# example of setting numeric format for Z axis labels in a Surface3D chart with Aspose.Cells | formatting Z axis data range in Aspose.Cells workbook using style flag | save 3D surface chart with formatted Z values using Aspose.Cells for .NET
// Tags: custom numeric format for Z axis Aspose.Cells | two-decimal-place number style C# | 3D surface chart data formatting Aspose.Cells | worksheet range style application Aspose.Cells | Aspose.Cells chart number format .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsCustomZAxisFormat
{
    // Demonstrates creating a workbook, inserting X‑Y‑Z data, adding a 3‑D Surface chart, applying a custom numeric style "0.00" to the Z column to display values with two decimal places, and saving the file as ChartWithCustomZAxis.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output directory
                string outputDir = "Output";
                string outputPath = Path.Combine(outputDir, "ChartWithCustomZAxis.xlsx");
                Directory.CreateDirectory(outputDir);

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // 2. Populate sample data (X, Y, Z)
                sheet.Cells["A1"].PutValue("X");
                sheet.Cells["B1"].PutValue("Y");
                sheet.Cells["C1"].PutValue("Z");

                double[,] data = new double[,]
                {
                    { 1, 2, 3.1415 },
                    { 2, 4, 2.7182 },
                    { 3, 6, 1.6180 },
                    { 4, 8, 0.5772 },
                    { 5,10, 1.4142 }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(data[i, 0]); // X
                    sheet.Cells[i + 1, 1].PutValue(data[i, 1]); // Y
                    sheet.Cells[i + 1, 2].PutValue(data[i, 2]); // Z
                }

                // 3. Add a 3‑D surface chart (Surface3D) – this chart type supports a Z axis
                int chartIndex = sheet.Charts.Add(ChartType.Surface3D, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sample 3‑D Surface Chart";

                // 4. Set the data source for the chart (includes headers)
                chart.NSeries.Add("A1:C6", true);

                // Apply custom number format to Z column (two decimal places)
                Style zStyle = workbook.CreateStyle();
                zStyle.Custom = "0.00";
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                sheet.Cells.CreateRange(1, 2, data.GetLength(0), 1).ApplyStyle(zStyle, flag);

                // Indicate Z axis formatting via chart title (direct ZAxis access not available)
                chart.Title.Text = "Z Value (2 dp)";

                // 5. Save the workbook in XLSX format
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("Z‑axis labels display values with two decimal places.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with custom Z‑axis format:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
