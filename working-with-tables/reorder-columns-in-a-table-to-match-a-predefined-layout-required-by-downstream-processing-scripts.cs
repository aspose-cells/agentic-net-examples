using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // For ListObject

namespace ColumnReorderExample
{
    class Program
    {
        /// <summary>
        /// Reorders columns of the first worksheet (or the first table) to match a predefined layout.
        /// The desired column order is defined in the <c>desiredColumns</c> array.
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            string[] desiredColumns = new string[]
            {
                "ID",
                "Name",
                "Date",
                "Amount",
                "Status"
            };

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Use the first worksheet as the source
                Worksheet sourceSheet = workbook.Worksheets[0];
                Cells sourceCells = sourceSheet.Cells;

                // Determine the header row (table header if present, otherwise first row)
                int headerRowIndex = 0;
                if (sourceSheet.ListObjects.Count > 0)
                {
                    ListObject table = sourceSheet.ListObjects[0];
                    headerRowIndex = table.StartRow;
                }

                // Build a map of column name -> column index based on the header row
                Dictionary<string, int> columnNameToIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                int maxColumn = sourceCells.MaxColumn;
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell headerCell = sourceCells[headerRowIndex, col];
                    if (headerCell != null && headerCell.Type != CellValueType.IsNull)
                    {
                        string headerText = headerCell.StringValue?.Trim();
                        if (!string.IsNullOrEmpty(headerText) && !columnNameToIndex.ContainsKey(headerText))
                        {
                            columnNameToIndex[headerText] = col;
                        }
                    }
                }

                // Verify that all desired columns exist
                List<string> missingColumns = new List<string>();
                foreach (string colName in desiredColumns)
                {
                    if (!columnNameToIndex.ContainsKey(colName))
                        missingColumns.Add(colName);
                }

                if (missingColumns.Count > 0)
                {
                    Console.WriteLine("The following required columns were not found in the source sheet:");
                    foreach (string missing in missingColumns)
                        Console.WriteLine($"  - {missing}");
                    Console.WriteLine("Reordering aborted.");
                    return;
                }

                // Create a new worksheet for reordered data
                Worksheet reorderedSheet = workbook.Worksheets.Add("Reordered");
                Cells reorderedCells = reorderedSheet.Cells;

                // Helper to copy a whole column (including all rows) from source to destination
                void CopyColumnData(Cells src, int srcCol, Cells dest, int destCol)
                {
                    int maxRow = src.MaxRow;
                    for (int row = 0; row <= maxRow; row++)
                    {
                        Cell srcCell = src[row, srcCol];
                        if (srcCell != null && srcCell.Type != CellValueType.IsNull)
                        {
                            Cell destCell = dest[row, destCol];
                            destCell.PutValue(srcCell.Value);
                            destCell.SetStyle(srcCell.GetStyle());
                        }
                    }
                }

                // Copy columns in the desired order
                for (int destCol = 0; destCol < desiredColumns.Length; destCol++)
                {
                    string colName = desiredColumns[destCol];
                    int sourceCol = columnNameToIndex[colName];
                    CopyColumnData(sourceCells, sourceCol, reorderedCells, destCol);
                }

                // Copy any additional columns that were not part of the desired layout
                int nextDestCol = desiredColumns.Length;
                foreach (var kvp in columnNameToIndex)
                {
                    if (Array.IndexOf(desiredColumns, kvp.Key) < 0)
                    {
                        CopyColumnData(sourceCells, kvp.Value, reorderedCells, nextDestCol);
                        nextDestCol++;
                    }
                }

                // Remove the original worksheet if only the reordered version is needed
                workbook.Worksheets.RemoveAt(sourceSheet.Index);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Columns reordered successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}