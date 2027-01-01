using System;
using System.IO;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Locks every cell whose font (foreground) uses the Hyperlink theme color.
    /// The workbook is then protected so the lock takes effect.
    /// </summary>
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // Input / Output handling
        // ------------------------------------------------------------
        string inputPath;
        string outputPath;

        if (args.Length >= 1)
        {
            inputPath = args[0];
        }
        else
        {
            Console.WriteLine("Please provide the path to the source workbook as the first argument.");
            return;
        }

        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            // Default output file next to input file
            outputPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? "",
                Path.GetFileNameWithoutExtension(inputPath) + "_Locked.xlsx");
        }

        // ------------------------------------------------------------
        // Verify input file exists
        // ------------------------------------------------------------
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: \"{inputPath}\"");
            return;
        }

        // ------------------------------------------------------------
        // Load workbook
        // ------------------------------------------------------------
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Process each worksheet
        // ------------------------------------------------------------
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Use the used range to limit iteration
            Aspose.Cells.Range usedRange = cells.MaxDisplayRange;
            int startRow = usedRange.FirstRow;
            int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
            int startCol = usedRange.FirstColumn;
            int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = cells[row, col];
                    // Skip empty cells – they have no style information
                    if (cell == null || cell.Type == CellValueType.IsNull)
                        continue;

                    // Retrieve the current style
                    Style style = cell.GetStyle();

                    // Check if the foreground (font) theme color is Hyperlink
                    ThemeColor fgTheme = style.ForegroundThemeColor;
                    if (fgTheme != null && fgTheme.ColorType == ThemeColorType.Hyperlink)
                    {
                        // Lock the cell
                        style.IsLocked = true;
                        cell.SetStyle(style);
                    }
                }
            }

            // --------------------------------------------------------
            // Protect the worksheet so that locked cells cannot be edited
            // --------------------------------------------------------
            try
            {
                // Protect all aspects (contents, objects, scenarios) without a password.
                sheet.Protect(ProtectionType.All);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to protect worksheet \"{sheet.Name}\": {ex.Message}");
            }
        }

        // ------------------------------------------------------------
        // Save the modified workbook
        // ------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}