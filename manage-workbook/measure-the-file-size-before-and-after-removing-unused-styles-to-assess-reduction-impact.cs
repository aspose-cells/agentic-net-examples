// Title: How to measure Excel workbook file size before and after removing unused styles using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells compare workbook size before and after RemoveUnusedStyles | How to get file size of an Excel workbook saved with Aspose.Cells .NET | Calculate percentage reduction of Excel file after removing unused styles in C# | Measure impact of RemoveUnusedStyles on .xlsx file size using Aspose.Cells | Save temporary copies of workbook to evaluate size change with Aspose.Cells
// Tags: removeunusedstyles file size impact | aspocells workbook size measurement | c# save workbook as xlsx for comparison | excel style cleanup size reduction | percentage reduction calculation aspocells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, saves a copy to capture the original file size, calls RemoveUnusedStyles to delete unused styles, saves a second copy, measures both file sizes, computes the byte and percentage reduction, and outputs the results. Optional cleanup of the temporary files is also shown.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <input_excel_file_path>");
            return;
        }

        string inputPath = args[0];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        // Determine temporary file names for the before/after saves
        string beforePath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", 
                                         Path.GetFileNameWithoutExtension(inputPath) + "_BeforeRemoveUnusedStyles.xlsx");
        string afterPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? "", 
                                        Path.GetFileNameWithoutExtension(inputPath) + "_AfterRemoveUnusedStyles.xlsx");

        try
        {
            // Load the workbook
            using (Workbook wb = new Workbook(inputPath))
            {
                // Save the original workbook (as‑is) to capture its size
                wb.Save(beforePath, SaveFormat.Xlsx);
                long sizeBefore = new FileInfo(beforePath).Length;
                Console.WriteLine($"Size before removing unused styles: {sizeBefore} bytes");

                // Remove unused styles
                wb.RemoveUnusedStyles();

                // Save after removal
                wb.Save(afterPath, SaveFormat.Xlsx);
                long sizeAfter = new FileInfo(afterPath).Length;
                Console.WriteLine($"Size after removing unused styles:  {sizeAfter} bytes");

                // Calculate reduction
                long reductionBytes = sizeBefore - sizeAfter;
                double reductionPercent = sizeBefore > 0
                    ? (double)reductionBytes / sizeBefore * 100
                    : 0;

                Console.WriteLine($"Reduction: {reductionBytes} bytes ({reductionPercent:F2}%)");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Optional cleanup of temporary files if you don't want to keep them
            // Uncomment the following lines to delete the temporary files after execution
            //if (File.Exists(beforePath)) File.Delete(beforePath);
            //if (File.Exists(afterPath)) File.Delete(afterPath);
        }
    }
}
