// Title: Add a slicer to the first column of an Excel table and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add slicer to ListObject column and save as XLSX | How to create an Excel slicer for a table column with Aspose.Cells .NET | Aspose.Cells example for adding slicer to existing workbook in C# | Generate slicer for Excel table programmatically using Aspose.Cells | Save workbook with slicer using Aspose.Cells for .NET
// Tags: Aspose.Cells ListObject slicer insertion | C# Excel slicer creation Aspose | save XLSX with slicer Aspose.Cells | sample data workbook initialization Aspose.Cells | Excel table slicer API C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerDemo
{
    // The sample loads an existing XLSX file or creates a new workbook with sample data, ensures a ListObject table exists, adds a slicer linked to the table's first column, assigns a name to the slicer, and saves the modified workbook as a new XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output_with_slicer.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a workbook with sample data
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Value");
                    cells["A2"].PutValue("A");
                    cells["B2"].PutValue(10);
                    cells["A3"].PutValue("B");
                    cells["B3"].PutValue(20);
                    cells["A4"].PutValue("A");
                    cells["B4"].PutValue(30);
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one table (ListObject) in the worksheet.
                ListObject table;
                if (worksheet.ListObjects.Count == 0)
                {
                    // Add a table covering the data range (A1:B4)
                    int tableIndex = worksheet.ListObjects.Add(0, 0, 3, 1, true);
                    table = worksheet.ListObjects[tableIndex];
                    // Optional: set a name for the table if the API supports it
                    // table.Name = "SampleTable"; // Commented out to avoid compile issues on older versions
                }
                else
                {
                    // Use the first existing table
                    table = worksheet.ListObjects[0];
                }

                // Choose the first column of the table for the slicer
                ListColumn slicerColumn = table.ListColumns[0];

                // Add a slicer linked to the chosen column.
                // Parameters: table, column, top-left row index, top-left column index (zero‑based)
                int slicerIndex = worksheet.Slicers.Add(table, slicerColumn, 1, 3);
                Slicer slicer = worksheet.Slicers[slicerIndex];

                // Optional: set a name for the slicer (helps identify it later)
                slicer.Name = "CategorySlicer";

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors – do not hide failures
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
