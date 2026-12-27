using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the source workbook (must exist in the working directory)
        string inputPath = "input.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file '{inputPath}' not found.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Prepare save options for compression levels
        var level1Options = new XlsbSaveOptions
        {
            CompressionType = OoxmlCompressionType.Level1   // Fast saving, lower compression
        };

        var level9Options = new XlsbSaveOptions
        {
            CompressionType = OoxmlCompressionType.Level9   // Maximum compression, slower saving
        };

        // Save with Level 1 compression and measure performance
        string outLevel1 = "output_level1.xlsb";
        var stopwatch = Stopwatch.StartNew();
        try
        {
            workbook.Save(outLevel1, level1Options);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving with Level1 compression: {ex.Message}");
            return;
        }
        stopwatch.Stop();
        long timeLevel1Ms = stopwatch.ElapsedMilliseconds;
        long sizeLevel1Bytes = new FileInfo(outLevel1).Length;

        // Save with Level 9 compression and measure performance
        string outLevel9 = "output_level9.xlsb";
        stopwatch.Restart();
        try
        {
            workbook.Save(outLevel9, level9Options);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving with Level9 compression: {ex.Message}");
            return;
        }
        stopwatch.Stop();
        long timeLevel9Ms = stopwatch.ElapsedMilliseconds;
        long sizeLevel9Bytes = new FileInfo(outLevel9).Length;

        // Output comparison results
        Console.WriteLine("Compression Performance Comparison:");
        Console.WriteLine($"Level 1 (fast) - Time: {timeLevel1Ms} ms, Size: {sizeLevel1Bytes} bytes");
        Console.WriteLine($"Level 9 (max)  - Time: {timeLevel9Ms} ms, Size: {sizeLevel9Bytes} bytes");
        Console.WriteLine();

        double speedRatio = timeLevel1Ms == 0 ? double.NaN : (double)timeLevel9Ms / timeLevel1Ms;
        double sizeRatio = sizeLevel1Bytes == 0 ? double.NaN : (double)sizeLevel9Bytes / sizeLevel1Bytes;

        Console.WriteLine($"Speed Ratio (Level9 / Level1): {(double.IsNaN(speedRatio) ? "N/A" : speedRatio.ToString("F2"))}");
        Console.WriteLine($"Size Ratio  (Level9 / Level1): {(double.IsNaN(sizeRatio) ? "N/A" : sizeRatio.ToString("F2"))}");
    }
}