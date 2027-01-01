// Title: C# callback for auditing SparklineGroup index and sparklines count during processing with Aspose.Cells
// Common Searches: c# aspose.cells how to log sparkline group index and count | aspose.cells sparkline groups callback example in .net | audit sparkline group processing using Aspose.Cells C# | retrieve number of sparklines per group Aspose.Cells | set line weight for all sparkline groups Aspose.Cells C#
// Tags: sparkline group audit callback Aspose.Cells | log sparkline group index C# | record count per sparkline group Aspose.Cells | process sparkline groups with callback .NET | set line weight sparkline group Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsGroupCallbackDemo
{
    // The sample defines a GroupProcessedCallback method that writes each SparklineGroup's zero‑based index and its sparklines count to the console. It creates a workbook, adds two SparklineGroup objects (line and column types) with sparklines for two rows, iterates through all groups to set a line weight, obtains the sparklines count, calls the audit callback, and saves the workbook as an XLSX file.
    class Program
    {
        /// <param name="groupIndex">Zero‑based index of the processed group.</param>
        /// <param name="recordCount">Number of records (sparklines) contained in the group.</param>
        static void GroupProcessedCallback(int groupIndex, int recordCount)
        {
            // Simple audit log to console – replace with file/DB logging as needed.
            Console.WriteLine($"[Audit] Group {groupIndex} processed – Record count: {recordCount}");
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data for sparklines (row 0, columns A‑D)
                cells["A1"].PutValue(5);
                cells["B1"].PutValue(2);
                cells["C1"].PutValue(1);
                cells["D1"].PutValue(3);

                // Additional rows to demonstrate multiple groups
                cells["A2"].PutValue(7);
                cells["B2"].PutValue(4);
                cells["C2"].PutValue(6);
                cells["D2"].PutValue(2);

                // -----------------------------------------------------------------
                // 2. Create two sparkline groups – each will be treated as a "group".
                // -----------------------------------------------------------------
                // Define the destination area for the first group (column E)
                CellArea destArea1 = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 4,
                    EndColumn = 4
                };
                int groupIdx1 = sheet.SparklineGroups.Add(SparklineType.Line, "A1:D1", false, destArea1);
                SparklineGroup group1 = sheet.SparklineGroups[groupIdx1];
                // Add a second sparkline to the same group (row 2, column E)
                group1.Sparklines.Add("A2:D2", 1, 4);

                // Define the destination area for the second group (column F)
                CellArea destArea2 = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 5,
                    EndColumn = 5
                };
                int groupIdx2 = sheet.SparklineGroups.Add(SparklineType.Column, "A1:D1", false, destArea2);
                SparklineGroup group2 = sheet.SparklineGroups[groupIdx2];
                // Add a sparkline for the second row as well
                group2.Sparklines.Add("A2:D2", 1, 5);

                // -----------------------------------------------------------------
                // 3. Process each sparkline group and invoke the callback after processing.
                // -----------------------------------------------------------------
                for (int i = 0; i < sheet.SparklineGroups.Count; i++)
                {
                    SparklineGroup currentGroup = sheet.SparklineGroups[i];

                    // Example processing: set the line weight for the whole group.
                    // (Sparkline itself does not expose a Weight property.)
                    currentGroup.LineWeight = 0.5; // arbitrary processing logic

                    // Record count = number of sparklines in this group.
                    int recordCount = currentGroup.Sparklines.Count;

                    // Invoke the audit callback.
                    GroupProcessedCallback(i, recordCount);
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify that groups were created.
                // -----------------------------------------------------------------
                string outputPath = "GroupCallbackDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
