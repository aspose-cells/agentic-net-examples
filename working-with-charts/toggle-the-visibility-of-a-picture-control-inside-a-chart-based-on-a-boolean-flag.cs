// Title: C# example: Show or hide a picture control in an Aspose.Cells chart using a Boolean flag
// Common Searches: C# Aspose.Cells how to conditionally add a picture to a chart | toggle picture visibility in an Excel chart with Aspose.Cells | add picture control to Aspose.Cells chart only when a flag is true | Aspose.Cells chart image visibility based on command line argument | programmatically hide chart picture in Aspose.Cells using C#
// Tags: conditional picture insertion Aspose.Cells chart | Aspose.Cells chart picture control visibility | C# add picture to Excel chart Aspose.Cells | toggle chart image with boolean Aspose.Cells | save workbook with chart and picture Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The program reads a true/false command‑line argument, creates a workbook with sample data, adds a column chart, and inserts a picture control at a fixed location only when the argument is true, then saves the file as ChartWithPicture.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // ------------------------------------------------------------
            // Expect a single command‑line argument: true  -> show picture
            //                                      false -> hide picture
            // ------------------------------------------------------------
            if (args.Length == 0 || !bool.TryParse(args[0], out bool showPicture))
            {
                Console.WriteLine("Usage: Program.exe <true|false>");
                return;
            }

            // ------------------------------------------------------------
            // 1. Create a workbook and add some data for the chart
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(30);

            // ------------------------------------------------------------
            // 2. Add a chart to the worksheet
            // ------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------------------------------------
            // 3. Insert a picture (picture control) into the worksheet
            //    only when visibility flag is true
            // ------------------------------------------------------------
            if (showPicture)
            {
                string picturePath = "sample.png";

                if (!File.Exists(picturePath))
                {
                    Console.WriteLine($"Error: Picture file '{picturePath}' not found.");
                    return;
                }

                // Add picture at a fixed location (row 10, column 0)
                int pictureIdx = sheet.Pictures.Add(10, 0, picturePath);
                Picture picture = sheet.Pictures[pictureIdx];
                // Additional picture formatting can be applied here if needed
            }

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            string outputFile = "ChartWithPicture.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputFile}'. Picture visibility set to {showPicture}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
