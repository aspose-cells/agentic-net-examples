// Title: Copy columns A‑D from a worksheet to a new XLS workbook using a custom LightCellsDataProvider in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy only columns A to D to a new workbook with LightCells | How to use LightCellsDataProvider to export selected columns in Aspose.Cells | Efficient column range copy from source.xlsx to dest.xls using Aspose.Cells .NET | Selective column extraction with LightCells mode in Aspose.Cells C# example | Copy first four columns of a worksheet to another file using Aspose.Cells LightCells
// Tags: LightCellsDataProvider column selection | copy selected columns Aspose.Cells | C# LightCells export to XLS | custom LightCells provider Aspose.Cells | efficient column copy Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads source.xlsx, creates a destination workbook, and uses a custom LightCellsDataProvider to copy only columns A through D (indices 0‑3) from the first worksheet into a new XLS file saved with XlsSaveOptions in LightCells mode, providing high‑performance selective column extraction.
class Program
{
    static void Main()
    {
        try
        {
            // Paths to the source and destination files
            string sourcePath = "source.xlsx";
            string destPath = "dest.xls";

            // Ensure the source file exists; create a simple workbook if it does not
            if (!File.Exists(sourcePath))
            {
                CreateSampleSource(sourcePath);
                Console.WriteLine($"Sample source workbook created at '{sourcePath}'.");
            }

            // Load the source workbook
            Workbook sourceWb = new Workbook(sourcePath);
            Worksheet sourceWs = sourceWb.Worksheets[0];

            // Create a new workbook for the destination (use the default sheet)
            Workbook destWb = new Workbook();

            // Configure LightCells save options with a custom provider that copies columns A‑D
            XlsSaveOptions saveOptions = new XlsSaveOptions
            {
                LightCellsDataProvider = new ColumnCopyLightCellsDataProvider(sourceWs)
            };

            // Save the destination workbook using LightCells mode
            destWb.Save(destPath, saveOptions);

            Console.WriteLine("Columns A‑D have been copied to the new workbook using LightCells.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Creates a simple source workbook with some data (used when the source file is missing)
    private static void CreateSampleSource(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        for (int row = 0; row < 10; row++)
        {
            for (int col = 0; col < 6; col++)
            {
                ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
            }
        }
        wb.Save(path, SaveFormat.Xlsx);
    }
}

// Custom LightCellsDataProvider that copies only columns A through D from a source worksheet
public class ColumnCopyLightCellsDataProvider : LightCellsDataProvider
{
    private readonly Worksheet _sourceWorksheet;
    private readonly int _maxRow;

    public ColumnCopyLightCellsDataProvider(Worksheet sourceWorksheet)
    {
        _sourceWorksheet = sourceWorksheet ?? throw new ArgumentNullException(nameof(sourceWorksheet));
        // Determine the last row that contains data in the source sheet
        _maxRow = sourceWorksheet.Cells.MaxDataRow;
    }

    // Process only the first sheet (index 0)
    public bool StartSheet(int sheetIndex) => sheetIndex == 0;

    // No special handling required at the start of a row
    public void StartRow(Row row) { }

    // Called for each cell that LightCells is about to write
    public void StartCell(Cell cell)
    {
        int col = cell.Column;
        int row = cell.Row;

        // Process only columns A (0) through D (3) and rows that exist in the source
        if (col <= 3 && row <= _maxRow)
        {
            Cell srcCell = _sourceWorksheet.Cells[row, col];
            cell.PutValue(srcCell.Value);
            cell.SetStyle(srcCell.GetStyle());
        }
    }

    // Continue to the next row without skipping any rows
    public int NextRow() => 0;

    // Continue to the next cell without skipping any cells
    public int NextCell() => 0;

    // Gather string values for better performance
    public bool IsGatherString() => true;
}
