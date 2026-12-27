using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook. Adjust as needed.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the range to sort.
            // Assuming the first row (row 0) contains headers and data starts from row 1.
            int startRow = 1;
            int startColumn = 0; // start from column A
            int totalRows = worksheet.Cells.MaxDataRow - startRow + 1;
            int totalColumns = worksheet.Cells.MaxDataColumn - startColumn + 1;

            if (totalRows <= 0 || totalColumns <= 0)
            {
                Console.WriteLine("No data found to sort.");
                return;
            }

            // Column U index (zero‑based). A=0, B=1, …, U=20.
            const int columnUIndex = 20;

            // Configure the DataSorter to sort by background (cell) color.
            DataSorter sorter = workbook.DataSorter;

            // Clear any previous sort keys.
            sorter.Clear();

            // Add a sort key:
            //   - column index: columnUIndex
            //   - sort on: cell background color
            //   - order: Ascending (so colors are ordered from light to dark)
            //   - customColor: null (use actual cell colors)
            sorter.AddKey(columnUIndex, SortOnType.CellColor, SortOrder.Ascending, null);

            // Perform the sort on the defined range.
            sorter.Sort(worksheet.Cells, startRow, startColumn, totalRows, totalColumns);

            // After sorting by color, ensure rows with empty background are placed at the bottom.
            // Aspose.Cells treats cells without explicit background as having Color.Empty.
            // We'll move any rows where column U has Color.Empty to the end while preserving order.

            int lastRow = startRow + totalRows - 1;
            for (int row = lastRow; row >= startRow; row--)
            {
                Cell cellU = worksheet.Cells[row, columnUIndex];
                // If the cell has no style or the background color is empty (i.e., default), treat as empty.
                bool isEmptyColor = cellU.GetStyle().ForegroundColor.IsEmpty || cellU.GetStyle().ForegroundColor.A == 0;
                if (isEmptyColor)
                {
                    // Copy the entire row to a temporary array.
                    object[] rowValues = new object[totalColumns];
                    for (int col = startColumn; col < startColumn + totalColumns; col++)
                    {
                        rowValues[col - startColumn] = worksheet.Cells[row, col].Value;
                    }

                    // Delete the current row.
                    worksheet.Cells.DeleteRow(row);

                    // Append the row at the bottom of the range.
                    int insertPos = startRow + totalRows - 1; // after deletion totalRows unchanged
                    worksheet.Cells.InsertRows(insertPos, 1);
                    for (int col = startColumn; col < startColumn + totalColumns; col++)
                    {
                        worksheet.Cells[insertPos, col].PutValue(rowValues[col - startColumn]);
                    }
                }
            }

            // Save the sorted workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Sorting completed. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}