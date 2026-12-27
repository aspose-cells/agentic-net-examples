using System;
using Aspose.Cells;

namespace FindErrorCellsInNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate data and a formula that will generate a division‑by‑zero error
                cells["A1"].PutValue(10);
                cells["B1"].PutValue(0);
                cells["C1"].Formula = "=A1/B1"; // #DIV/0!

                // D1 contains a valid formula
                cells["D1"].Formula = "=SUM(A1:B1)";

                // Force calculation so that error values are materialized
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Define a named range that includes the cells we want to search
                // -----------------------------------------------------------------
                int nameIndex = workbook.Worksheets.Names.Add("ErrorRange");
                Name errorRangeName = workbook.Worksheets.Names[nameIndex];
                errorRangeName.RefersTo = "=Sheet1!$A$1:$D$1";

                // Retrieve the actual range object for convenience
                Aspose.Cells.Range errorRange = workbook.Worksheets.GetRangeByName("ErrorRange");

                // Compute the last row/column of the range (Range does not expose LastRow/LastColumn)
                int rangeFirstRow = errorRange.FirstRow;
                int rangeFirstColumn = errorRange.FirstColumn;
                int rangeLastRow = rangeFirstRow + errorRange.RowCount - 1;
                int rangeLastColumn = rangeFirstColumn + errorRange.ColumnCount - 1;

                // -----------------------------------------------------------------
                // 3. Configure FindOptions (default options are sufficient for this case)
                // -----------------------------------------------------------------
                FindOptions findOptions = new FindOptions(); // use defaults (search in values)

                // The error text we are interested in
                const string divZeroError = "#DIV/0!";

                // -----------------------------------------------------------------
                // 4. Search within the named range using Find
                // -----------------------------------------------------------------
                // Starting cell for the search – the top‑left cell of the range
                Cell startCell = cells[rangeFirstRow, rangeFirstColumn];

                Console.WriteLine($"Searching for error \"{divZeroError}\" inside named range \"{errorRangeName.Text}\"...");

                bool anyFound = false;
                while (true)
                {
                    // Perform the search; Find returns a Cell object (null if not found)
                    Cell foundCell = cells.Find(divZeroError, startCell, findOptions);

                    if (foundCell == null)
                        break; // No more matches

                    // Verify that the found cell is still inside the named range
                    if (foundCell.Row > rangeLastRow || foundCell.Column > rangeLastColumn)
                        break; // Outside the range – stop searching

                    Console.WriteLine("Found error at cell: " + foundCell.Name);
                    anyFound = true;

                    // Prepare the next start cell – the cell right after the found one
                    int nextRow = foundCell.Row;
                    int nextCol = foundCell.Column + 1;

                    if (nextCol > rangeLastColumn)
                    {
                        nextCol = rangeFirstColumn;
                        nextRow++;
                    }

                    if (nextRow > rangeLastRow)
                        break; // Passed the bottom of the range

                    startCell = cells[nextRow, nextCol];
                }

                if (!anyFound)
                {
                    Console.WriteLine($"No cells with error \"{divZeroError}\" were found in the named range.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional – demonstrates that the file is valid)
                // -----------------------------------------------------------------
                string outputPath = "FindErrorCellsResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}