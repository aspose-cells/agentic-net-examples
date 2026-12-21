// Title: C# guide: Load an Excel workbook, save original, remove unused styles with Aspose.Cells, and save the cleaned file
// Common Searches: asp.net remove unused styles from an existing .xlsx using Aspose.Cells C# | c# Aspose.Cells RemoveUnusedStyles example showing before and after files | how to get CountOfStylesInPool before and after cleaning with Aspose.Cells | create sample workbook with extra styles and clean them using Aspose.Cells C# | save workbook before removing unused styles Aspose.Cells .NET
// Tags: Aspose.Cells RemoveUnusedStyles C# | Excel style pool cleanup .NET | CountOfStylesInPool Aspose.Cells | sample workbook with unused styles Aspose.Cells | save workbook before and after style removal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook (either from a supplied path or a generated sample containing redundant styles), saves the original file, invokes wb.RemoveUnusedStyles() to purge styles no longer referenced, displays the style count before and after cleanup, and saves the cleaned workbook to a separate file.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            string inputPath;
            string beforePath = "BeforeRemoveUnusedStyles.xlsx";
            string afterPath = "AfterRemoveUnusedStyles.xlsx";

            // If a file path is supplied, use it; otherwise create a sample workbook.
            if (args.Length > 0 && File.Exists(args[0]))
            {
                inputPath = args[0];
                Console.WriteLine($"Loading workbook from \"{inputPath}\".");
                Workbook wb = new Workbook(inputPath);
                ProcessWorkbook(wb, beforePath, afterPath);
            }
            else
            {
                Console.WriteLine("No valid input file supplied. Creating a sample workbook with unused styles.");
                Workbook wb = CreateSampleWorkbook();
                ProcessWorkbook(wb, beforePath, afterPath);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet sheet = wb.Worksheets[0];
        Cells cells = sheet.Cells;

        // Create 10 rows with distinct styles
        for (int i = 0; i < 10; i++)
        {
            Cell cell = cells[i, 0];
            cell.PutValue($"Item {i + 1}");

            Style style = wb.CreateStyle();
            style.Font.Name = "Arial";
            style.Font.Size = 10 + i;
            style.Font.IsBold = (i % 2 == 0);
            style.ForegroundColor = i % 3 == 0 ? System.Drawing.Color.LightBlue : System.Drawing.Color.LightGreen;
            style.Pattern = BackgroundType.Solid;

            cell.SetStyle(style);
        }

        // Delete the last five rows – their styles become unused
        sheet.Cells.DeleteRows(5, 5);

        return wb;
    }

    /// <summary>
    /// Saves the workbook before and after removing unused styles, and prints style counts.
    /// </summary>
    private static void ProcessWorkbook(Workbook wb, string beforePath, string afterPath)
    {
        Console.WriteLine($"Initial style count in pool: {wb.CountOfStylesInPool}");

        // Save before cleaning
        wb.Save(beforePath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved before cleaning: {beforePath}");

        // Remove unused styles
        wb.RemoveUnusedStyles();

        Console.WriteLine($"Style count after removal: {wb.CountOfStylesInPool}");

        // Save after cleaning
        wb.Save(afterPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved after cleaning: {afterPath}");
    }
}
