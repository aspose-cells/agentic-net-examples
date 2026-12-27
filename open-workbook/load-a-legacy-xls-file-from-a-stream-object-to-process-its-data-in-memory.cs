using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the legacy XLS file. You can pass the path as a command‑line argument.
        string xlsPath = args.Length > 0 ? args[0] : "sample.xls";

        if (!File.Exists(xlsPath))
        {
            Console.WriteLine($"File not found: {xlsPath}");
            return;
        }

        try
        {
            // Open the file as a read‑only stream.
            using (FileStream stream = new FileStream(xlsPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                // Configure load options (auto‑detect format) and prefer memory‑efficient loading.
                LoadOptions loadOptions = new LoadOptions
                {
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // Load the workbook from the stream using the specified load options.
                Workbook workbook = new Workbook(stream, loadOptions);

                Console.WriteLine($"Workbook loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // Iterate through each worksheet and output its cell values.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Console.WriteLine($"\nWorksheet: {worksheet.Name}");
                    Cells cells = worksheet.Cells;

                    // Determine the used range of the worksheet.
                    Aspose.Cells.Range usedRange = cells.MaxDisplayRange;
                    if (usedRange == null)
                    {
                        Console.WriteLine("  (empty worksheet)");
                        continue;
                    }

                    int startRow = usedRange.FirstRow;
                    int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                    int startCol = usedRange.FirstColumn;
                    int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                    for (int row = startRow; row <= endRow; row++)
                    {
                        for (int col = startCol; col <= endCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell.Value != null)
                            {
                                // Print the string representation of the cell value.
                                Console.Write($"{cell.StringValue}\t");
                            }
                            else
                            {
                                Console.Write("\t");
                            }
                        }
                        Console.WriteLine();
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading or processing the XLS file: {ex.Message}");
        }
    }
}