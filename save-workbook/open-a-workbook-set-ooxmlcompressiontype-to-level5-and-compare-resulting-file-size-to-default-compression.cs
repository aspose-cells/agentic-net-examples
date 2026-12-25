using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with enough data to see compression effect
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate 1000 rows × 10 columns with sample text
            for (int row = 0; row < 1000; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1} - Sample data for compression test.");
                }
            }

            // -----------------------------------------------------------------
            // 2. Save with the default Ooxml compression (Level6)
            // -----------------------------------------------------------------
            string defaultPath = "DefaultCompression.xlsx";
            workbook.Save(defaultPath, SaveFormat.Xlsx);
            long defaultSize = new FileInfo(defaultPath).Length;
            Console.WriteLine($"Default compression (Level6) file size: {defaultSize:N0} bytes");

            // -----------------------------------------------------------------
            // 3. Save with OoxmlCompressionType set to Level5
            // -----------------------------------------------------------------
            OoxmlSaveOptions level5Options = new OoxmlSaveOptions
            {
                CompressionType = OoxmlCompressionType.Level5
            };

            string level5Path = "Level5Compression.xlsx";
            workbook.Save(level5Path, level5Options);
            long level5Size = new FileInfo(level5Path).Length;
            Console.WriteLine($"Level5 compression file size: {level5Size:N0} bytes");

            // -----------------------------------------------------------------
            // 4. Compare the two file sizes
            // -----------------------------------------------------------------
            long diff = defaultSize - level5Size;
            double percentChange = (double)diff / defaultSize * 100;

            Console.WriteLine();
            Console.WriteLine("Comparison Result:");
            Console.WriteLine($"Size difference: {diff:N0} bytes");
            Console.WriteLine($"Percentage change: {percentChange:F2}% {(diff > 0 ? "smaller" : "larger")} than default compression.");

            // Clean up (optional)
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}