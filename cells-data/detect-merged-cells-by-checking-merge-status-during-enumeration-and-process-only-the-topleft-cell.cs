using Aspose.Cells;

class MergedCellProcessor
{
    static void Main()
    {
        // Load an existing workbook (replace with your file path)
        var workbook = new Workbook("input.xlsx");

        // Get the first worksheet
        var worksheet = workbook.Worksheets[0];
        var cells = worksheet.Cells;

        // Enumerate all cells in the used range
        foreach (Cell cell in cells)
        {
            // Check if the cell belongs to a merged region
            if (cell.IsMerged)
            {
                // Get the merged range that the cell belongs to
                var mergedRange = cell.GetMergedRange();

                // Process only the top‑left cell of the merged region
                if (mergedRange.FirstRow == cell.Row && mergedRange.FirstColumn == cell.Column)
                {
                    // TODO: Add your processing logic for the merged region here
                    // Example: set a value in the top‑left cell
                    cell.PutValue("MergedTopLeft");
                }
            }
            else
            {
                // Process regular (non‑merged) cells here
                // Example: set a value in the cell
                cell.PutValue("Single");
            }
        }

        // Save the workbook (replace with your desired output path)
        workbook.Save("output.xlsx");
    }
}