// Title: Create a cell‑by‑cell diff report between two Excel worksheets using Aspose.Cells enumerators in C#
// Common Searches: how to compare two Excel worksheets cell by cell with Aspose.Cells in C# | using Aspose.Cells enumerator to generate a worksheet diff report | C# code to find mismatched cells between two workbooks with Aspose | generate Excel diff file that lists extra cells in each workbook using Aspose.Cells | compare first worksheets of two .xlsx files and export differences with Aspose.Cells
// Tags: Aspose.Cells cell enumeration worksheet comparison | Excel diff report generation C# | compare worksheets using Range enumerator Aspose | detect mismatched cells in workbook comparison | extra cell detection in Excel files Aspose.Cells | generate mismatch report workbook C# Aspose

using System;
using System.Collections;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace WorksheetDiff
{
    // The sample loads two .xlsx workbooks, creates ranges that cover the combined used area of their first worksheets, iterates both ranges simultaneously with IEnumerator objects, records any value mismatches and cells that exist only in one workbook, writes these details to a new workbook as a diff report, and saves the report.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorksheetDiff.exe <Workbook1.xlsx> <Workbook2.xlsx> [DiffReport.xlsx]");
                return;
            }

            string workbookPath1 = args[0];
            string workbookPath2 = args[1];
            string diffReportPath = args.Length >= 3 ? args[2] : "DiffReport.xlsx";

            // Verify input files exist
            if (!File.Exists(workbookPath1))
            {
                Console.WriteLine($"Error: File not found -> {workbookPath1}");
                return;
            }
            if (!File.Exists(workbookPath2))
            {
                Console.WriteLine($"Error: File not found -> {workbookPath2}");
                return;
            }

            try
            {
                // Load the two workbooks
                Workbook wb1 = new Workbook(workbookPath1);
                Workbook wb2 = new Workbook(workbookPath2);

                // For simplicity we compare the first worksheet of each workbook.
                Worksheet ws1 = wb1.Worksheets[0];
                Worksheet ws2 = wb2.Worksheets[0];

                // Determine the maximal used range across both sheets
                int maxRow = Math.Max(ws1.Cells.MaxDataRow, ws2.Cells.MaxDataRow);
                int maxCol = Math.Max(ws1.Cells.MaxDataColumn, ws2.Cells.MaxDataColumn);

                // Create ranges that cover the whole used area
                AsposeRange range1 = ws1.Cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);
                AsposeRange range2 = ws2.Cells.CreateRange(0, 0, maxRow + 1, maxCol + 1);

                // Obtain enumerators for both ranges
                IEnumerator enum1 = range1.GetEnumerator();
                IEnumerator enum2 = range2.GetEnumerator();

                // Prepare a workbook to hold the diff report
                Workbook diffReport = new Workbook();
                Worksheet diffSheet = diffReport.Worksheets[0];
                Cells diffCells = diffSheet.Cells;

                // Write header row
                diffCells[0, 0].PutValue("Cell Address");
                diffCells[0, 1].PutValue("Workbook 1 Value");
                diffCells[0, 2].PutValue("Workbook 2 Value");
                diffCells[0, 3].PutValue("Status");

                int diffRowIndex = 1; // start after header

                // Iterate through both enumerators simultaneously
                while (enum1.MoveNext() && enum2.MoveNext())
                {
                    Cell cell1 = enum1.Current as Cell;
                    Cell cell2 = enum2.Current as Cell;

                    if (cell1 == null || cell2 == null)
                        continue;

                    string val1 = cell1.Value?.ToString() ?? string.Empty;
                    string val2 = cell2.Value?.ToString() ?? string.Empty;

                    if (!val1.Equals(val2))
                    {
                        diffCells[diffRowIndex, 0].PutValue(cell1.Name);
                        diffCells[diffRowIndex, 1].PutValue(val1);
                        diffCells[diffRowIndex, 2].PutValue(val2);
                        diffCells[diffRowIndex, 3].PutValue("Mismatch");
                        diffRowIndex++;
                    }
                }

                // Remaining cells in workbook 1
                while (enum1.MoveNext())
                {
                    Cell cell1 = enum1.Current as Cell;
                    if (cell1 == null) continue;

                    string val1 = cell1.Value?.ToString() ?? string.Empty;
                    diffCells[diffRowIndex, 0].PutValue(cell1.Name);
                    diffCells[diffRowIndex, 1].PutValue(val1);
                    diffCells[diffRowIndex, 2].PutValue(string.Empty);
                    diffCells[diffRowIndex, 3].PutValue("Extra in Workbook 1");
                    diffRowIndex++;
                }

                // Remaining cells in workbook 2
                while (enum2.MoveNext())
                {
                    Cell cell2 = enum2.Current as Cell;
                    if (cell2 == null) continue;

                    string val2 = cell2.Value?.ToString() ?? string.Empty;
                    diffCells[diffRowIndex, 0].PutValue(cell2.Name);
                    diffCells[diffRowIndex, 1].PutValue(string.Empty);
                    diffCells[diffRowIndex, 2].PutValue(val2);
                    diffCells[diffRowIndex, 3].PutValue("Extra in Workbook 2");
                    diffRowIndex++;
                }

                // Save the diff report
                diffReport.Save(diffReportPath);
                Console.WriteLine($"Diff report generated: {diffReportPath}");
                Console.WriteLine($"Total mismatches / extra cells recorded: {diffRowIndex - 1}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
