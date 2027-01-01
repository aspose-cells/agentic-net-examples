// Title: Measure Excel to PDF conversion time with Stopwatch in Aspose.Cells for .NET
// Common Searches: C# code to profile Aspose.Cells Excel to PDF conversion duration | using Stopwatch to log load and save times when converting workbook with Aspose.Cells | how to benchmark Excel workbook conversion performance in .NET | measure total conversion latency for Aspose.Cells SaveFormat.Pdf | log elapsed milliseconds for workbook loading and PDF saving with Aspose.Cells
// Tags: stopwatch timing workbook load Aspose.Cells | excel to pdf conversion performance Aspose.Cells | benchmark workbook save latency .NET | measure conversion duration Aspose.Cells | performance profiling Aspose.Cells PDF export

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

// The example checks for the source Excel file, loads it into an Aspose.Cells Workbook while timing the load with a Stopwatch, saves the workbook as a PDF with another Stopwatch, and then outputs the load, save, and total conversion times in milliseconds, including robust exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Input Excel file (must exist in the working directory or provide a full path)
        string inputFile = "sample.xlsx";

        // Output file – conversion target (PDF in this example)
        string outputFile = "sample_converted.pdf";

        // Verify that the input file exists before proceeding
        if (!File.Exists(inputFile))
        {
            Console.Error.WriteLine($"[Error] Input file not found: {Path.GetFullPath(inputFile)}");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // Measure the time required to load the workbook
            // -----------------------------------------------------------------
            Stopwatch loadTimer = Stopwatch.StartNew();
            Workbook workbook = new Workbook(inputFile);
            loadTimer.Stop();

            Console.WriteLine($"[Info] Workbook loaded in {loadTimer.Elapsed.TotalMilliseconds:F2} ms.");

            // -----------------------------------------------------------------
            // Measure the time required to save/convert the workbook to PDF
            // -----------------------------------------------------------------
            Stopwatch saveTimer = Stopwatch.StartNew();
            workbook.Save(outputFile, SaveFormat.Pdf);
            saveTimer.Stop();

            Console.WriteLine($"[Info] Workbook saved as PDF in {saveTimer.Elapsed.TotalMilliseconds:F2} ms.");

            // -----------------------------------------------------------------
            // Overall conversion duration (load + save)
            // -----------------------------------------------------------------
            double totalMs = loadTimer.Elapsed.TotalMilliseconds + saveTimer.Elapsed.TotalMilliseconds;
            Console.WriteLine($"[Summary] Total conversion duration: {totalMs:F2} ms.");
        }
        catch (Exception ex)
        {
            // Log any unexpected exceptions without suppressing them
            Console.Error.WriteLine($"[Exception] {ex.GetType().FullName}: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
