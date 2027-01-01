// Title: How to copy only visible (non‑hidden) rows from one Excel worksheet to another workbook using Aspose.Cells for .NET
// Common Searches: asp.net copy only visible rows from Excel using Aspose.Cells | c# exclude hidden rows when copying rows with Aspose.Cells CopyRow | filter out rows with zero height before copying in Aspose.Cells | copy visible rows between workbooks in C# Aspose.Cells example | Aspose.Cells copy rows while ignoring hidden rows in .NET
// Tags: copy visible rows Aspose.Cells | exclude hidden rows Excel C# | row height check Aspose.Cells | copy rows between workbooks Aspose.Cells | filter rows by visibility Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExcludeHiddenRowsCopy
{
    // The sample loads a source XLSX workbook, identifies rows whose height is not zero (i.e., not hidden), copies each visible row to a new worksheet in a separate workbook using Cells.CopyRow, and saves the result as a new Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string sourceFile = "source.xlsx";
            string resultFile = "result.xlsx";

            // Verify source file exists
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Source file not found: {sourceFile}");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(sourceFile);
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                // Create a new workbook for the result (use the default first sheet)
                Workbook destWorkbook = new Workbook();
                Worksheet destSheet = destWorkbook.Worksheets[0];
                destSheet.Name = "CopiedData";

                // Determine the last row that contains data
                int maxRow = sourceSheet.Cells.MaxDataRow;

                // Collect indices of rows that are not hidden
                List<int> visibleRows = new List<int>();
                for (int row = 0; row <= maxRow; row++)
                {
                    // A hidden row has a height of 0
                    if (sourceSheet.Cells.GetRowHeight(row) != 0)
                    {
                        visibleRows.Add(row);
                    }
                }

                Console.WriteLine($"Total rows with data: {maxRow + 1}");
                Console.WriteLine($"Visible rows to copy: {visibleRows.Count}");

                // Copy visible rows one by one
                int destRowIndex = 0;
                foreach (int srcRowIndex in visibleRows)
                {
                    // Copy a single row from source to destination
                    destSheet.Cells.CopyRow(sourceSheet.Cells, srcRowIndex, destRowIndex);
                    destRowIndex++;
                }

                // Save the result workbook
                destWorkbook.Save(resultFile, SaveFormat.Xlsx);
                Console.WriteLine($"Copy operation completed. Result saved to: {resultFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
