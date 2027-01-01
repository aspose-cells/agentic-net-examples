// Title: C# unit test that validates Aspose.Cells smart marker replacement produces the expected worksheet values
// Common Searches: how to write a unit test for Aspose.Cells smart markers in C# | verify that WorkbookDesigner replaces smart markers with DataTable values | C# test to compare Excel cell values after processing smart markers | assert smart marker output matches expected data in Aspose.Cells | unit testing smart marker replacement using Aspose.Cells and NUnit
// Tags: Aspose.Cells smart marker verification | WorkbookDesigner data source unit test | C# Excel smart marker validation | DataTable binding to smart markers Aspose.Cells | expected cell value comparison Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example creates a DataTable with sample data, builds an in‑memory workbook containing smart markers that reference the table, processes the markers with WorkbookDesigner, and then iterates over the generated rows comparing each cell's string value to a predefined expected matrix. Mismatches are reported, and the workbook can be saved for visual inspection, providing a complete C# unit‑test pattern for validating smart marker replacement.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare the data source (DataTable)
            DataTable dt = new DataTable("People");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));
            dt.Columns.Add("Score", typeof(double));

            dt.Rows.Add("Alice", 30, 85.5);
            dt.Rows.Add("Bob", 25, 92.0);
            dt.Rows.Add("Charlie", 28, 78.0);

            // 2. Create a workbook template with smart markers
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Template";

            // Header row
            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("Age");
            ws.Cells["C1"].PutValue("Score");

            // Smart marker row (use table name "People")
            ws.Cells["A2"].PutValue("&=People.Name");
            ws.Cells["B2"].PutValue("&=People.Age");
            ws.Cells["C2"].PutValue("&=People.Score");

            // 3. Process smart markers using WorkbookDesigner
            WorkbookDesigner designer = new WorkbookDesigner(wb);
            designer.SetDataSource("People", dt); // bind the DataTable
            designer.Process();

            // 4. Verify that the smart markers were replaced correctly
            string[,] expected = new string[,]
            {
                { "Alice", "30", "85.5" },
                { "Bob",   "25", "92"   },
                { "Charlie","28","78"  }
            };

            bool allMatch = true;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                // Data starts at row 2 in Excel (index 1 in zero‑based API)
                int rowIndex = i + 1;

                string actualName  = ws.Cells[rowIndex, 0].StringValue;
                string actualAge   = ws.Cells[rowIndex, 1].StringValue;
                string actualScore = ws.Cells[rowIndex, 2].StringValue;

                if (actualName != expected[i, 0] ||
                    actualAge != expected[i, 1] ||
                    actualScore != expected[i, 2])
                {
                    allMatch = false;
                    Console.WriteLine($"Mismatch at row {rowIndex + 1}:");
                    Console.WriteLine($"  Expected: {expected[i,0]}, {expected[i,1]}, {expected[i,2]}");
                    Console.WriteLine($"  Actual:   {actualName}, {actualAge}, {actualScore}");
                }
            }

            if (allMatch)
            {
                Console.WriteLine("Smart marker replacement test passed. All cell values match expected results.");
            }
            else
            {
                throw new Exception("Smart marker replacement test failed. See mismatches above.");
            }

            // Optional: Save the resulting workbook for visual inspection
            string outputPath = "SmartMarkerResult.xlsx";
            try
            {
                // Ensure the directory exists
                string dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                wb.Save(outputPath);
                Console.WriteLine($"Result workbook saved to: {outputPath}");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine("Failed to save workbook: " + saveEx.Message);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
            Environment.Exit(1);
        }
    }
}
