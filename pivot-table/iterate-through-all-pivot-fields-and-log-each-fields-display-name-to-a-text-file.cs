// Title: Log each PivotTable field’s display name to a text file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to write pivot table field names to a txt file | iterate through PivotTable BaseFields and save DisplayName with Aspose.Cells | export pivot field display names to a log file in .NET using Aspose.Cells API | Aspose.Cells .NET sample code for listing pivot table fields to a text document | save Excel pivot table field metadata to a file using Aspose.Cells C#
// Tags: Aspose.Cells pivot table field enumeration C# | write pivot field display names to text file | BaseFields collection iteration Aspose.Cells | export pivot metadata Aspose.Cells .NET | log Excel pivot fields using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotFieldLogger
{
    // The example loads (or creates) an Excel workbook, accesses the first worksheet's first PivotTable, iterates over its BaseFields collection, and writes each field's DisplayName to a specified text file while also printing the names to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string workbookPath = "PivotSample.xlsx";
            string logPath = "PivotFields.txt";

            try
            {
                // Load existing workbook or create a sample one if it does not exist
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    workbook = CreateSampleWorkbookWithPivot();
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(workbookPath)}'.");
                }

                // Assume the first worksheet contains the pivot table
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one pivot table
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the worksheet.");
                    return;
                }

                // Get the first pivot table (you can adjust the index or name as required)
                PivotTable pivot = sheet.PivotTables[0];

                // Open the log file for writing
                using (StreamWriter writer = new StreamWriter(logPath, false))
                {
                    // Iterate through all base fields (this collection contains every field used by the pivot table)
                    foreach (PivotField field in pivot.BaseFields)
                    {
                        // Write the display name of each field to the file
                        writer.WriteLine(field.DisplayName);
                        Console.WriteLine($"Logged field: {field.DisplayName}");
                    }
                }

                Console.WriteLine($"All pivot field display names have been written to '{Path.GetFullPath(logPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <returns>A Workbook instance containing a pivot table.</returns>
        private static Workbook CreateSampleWorkbookWithPivot()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Sample data
            string[,] data = new string[,]
            {
                { "Product", "Category", "Quantity" },
                { "Apple",   "Fruit",    "10" },
                { "Banana",  "Fruit",    "15" },
                { "Carrot",  "Vegetable","20" },
                { "Lettuce", "Vegetable","12" }
            };

            // Populate cells
            for (int r = 0; r < data.GetLength(0); r++)
            {
                for (int c = 0; c < data.GetLength(1); c++)
                {
                    cells[r, c].PutValue(data[r, c]);
                }
            }

            // Add a pivot table covering the data range
            int pivotIndex = ws.PivotTables.Add("=Sheet1!A1:C5", "E3", "SamplePivot");
            PivotTable pivot = ws.PivotTables[pivotIndex];

            // Configure fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

            // Refresh and calculate
            pivot.RefreshData();
            pivot.CalculateData();

            return wb;
        }
    }
}
