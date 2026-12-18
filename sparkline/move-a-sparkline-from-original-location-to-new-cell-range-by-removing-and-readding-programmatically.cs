// Title: Programmatically move a sparkline to a new cell range in an Excel workbook using Aspose.Cells for .NET
// Common Searches: asp.net code to relocate a sparkline in Excel with Aspose.Cells | c# remove sparkline and add it at a different cell using Aspose.Cells API | how to change sparkline position programmatically in Aspose.Cells .NET | example of moving sparkline to another column in an Excel file with Aspose.Cells | Aspose.Cells tutorial for deleting and recreating a sparkline at a new location
// Tags: Aspose.Cells sparkline relocation | Aspose.Cells move sparkline programmatically | Aspose.Cells sparkline group manipulation | Aspose.Cells add sparkline to new range | Aspose.Cells remove sparkline method

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineMover
{
    // The sample loads an existing workbook (or creates one with a line sparkline), extracts the first sparkline's data range and coordinates, removes that sparkline, then adds a new sparkline with the same data range at a shifted column position, and finally saves the workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output workbooks
            string inputPath = "SparklineOriginal.xlsx";
            string outputPath = "SparklineMoved.xlsx";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            // Load existing workbook if it exists; otherwise create a sample workbook with a sparkline.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a sparkline.");
                workbook = CreateSampleWorkbookWithSparkline();
                try
                {
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // The worksheet that contains the sparkline (assume first worksheet)
            Worksheet sheet = workbook.Worksheets[0];

            // Verify that there is at least one sparkline group
            if (sheet.SparklineGroups == null || sheet.SparklineGroups.Count == 0)
            {
                Console.WriteLine("No sparkline groups found in the worksheet. Nothing to move.");
                return;
            }

            // Work with the first sparkline group
            SparklineGroup sparklineGroup = sheet.SparklineGroups[0];
            SparklineCollection sparklineCollection = sparklineGroup.Sparklines;

            // Verify that there is at least one sparkline
            if (sparklineCollection == null || sparklineCollection.Count == 0)
            {
                Console.WriteLine("Sparkline group exists but contains no sparklines. Nothing to move.");
                return;
            }

            // Get the first sparkline (you could iterate over all if needed)
            Sparkline originalSparkline = sparklineCollection[0];

            // Store the original data range and location
            string dataRange = originalSparkline.DataRange; // e.g., "A1:D1"
            int originalRow = originalSparkline.Row;
            int originalColumn = originalSparkline.Column;

            Console.WriteLine($"Original sparkline located at Row={originalRow}, Column={originalColumn}, DataRange=\"{dataRange}\".");

            // Remove the original sparkline
            try
            {
                sparklineCollection.RemoveSparkline(originalSparkline);
                Console.WriteLine("Original sparkline removed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to remove original sparkline: {ex.Message}");
                return;
            }

            // Define new location for the sparkline (e.g., move one column to the right)
            int newRow = originalRow;          // keep the same row
            int newColumn = originalColumn + 2; // shift two columns to the right

            // Add the sparkline at the new location using the same data range
            try
            {
                int newIndex = sparklineCollection.Add(dataRange, newRow, newColumn);
                Console.WriteLine($"New sparkline added at Row={newRow}, Column={newColumn}, DataRange=\"{dataRange}\" (Index={newIndex}).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add new sparkline: {ex.Message}");
                return;
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with moved sparkline saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save the workbook: {ex.Message}");
            }
        }

        /// <returns>A Workbook instance with sample data and a sparkline.</returns>
        private static Workbook CreateSampleWorkbookWithSparkline()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data in A1:D1
            ws.Cells["A1"].PutValue(5);
            ws.Cells["B1"].PutValue(2);
            ws.Cells["C1"].PutValue(1);
            ws.Cells["D1"].PutValue(3);

            // Define where the sparkline will be placed (E1)
            CellArea location = new CellArea
            {
                StartRow = 0,
                EndRow = 0,
                StartColumn = 4, // Column E (0‑based index)
                EndColumn = 4
            };

            // Add a sparkline group of type Line
            int groupIndex = ws.SparklineGroups.Add(SparklineType.Line, "A1:D1", false, location);
            SparklineGroup group = ws.SparklineGroups[groupIndex];

            // Add the sparkline to the group (the Add method also creates the sparkline)
            group.Sparklines.Add("A1:D1", 0, 4);

            // Optional: customize appearance
            group.ShowHighPoint = true;
            group.ShowLowPoint = true;
            group.HighPointColor.Color = System.Drawing.Color.Green;
            group.LowPointColor.Color = System.Drawing.Color.Red;
            group.SeriesColor.Color = System.Drawing.Color.Orange;
            group.LineWeight = 1.0;

            return wb;
        }
    }
}
