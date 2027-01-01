using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output workbook path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];
        string logPath = "PageSetupChanges.log";

        // Start logging
        Log(logPath, $"--- PageSetup change logging started at {DateTime.Now} ---");
        Log(logPath, $"Input file: {inputPath}");
        Log(logPath, $"Output file: {outputPath}");

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Log(logPath, $"ERROR: Input file not found: {inputPath}");
            Console.WriteLine($"Input file not found: {inputPath}");
            Log(logPath, $"--- PageSetup change logging finished at {DateTime.Now} ---");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Log(logPath, $"Workbook loaded successfully. Worksheet count: {workbook.Worksheets.Count}");

            // Iterate through each worksheet and apply page‑setup changes while logging them
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Log(logPath, $"Processing worksheet: \"{sheet.Name}\"");

                PageSetup pageSetup = sheet.PageSetup;

                // Change PaperSize and log previous / new values
                LogPageSetupChange(logPath, sheet.Name, "PaperSize", () =>
                {
                    PaperSizeType oldSize = pageSetup.PaperSize;
                    pageSetup.PaperSize = PaperSizeType.PaperA4;
                    PaperSizeType newSize = pageSetup.PaperSize;
                    return (oldSize.ToString(), newSize.ToString());
                });

                // Change Orientation and log previous / new values
                LogPageSetupChange(logPath, sheet.Name, "Orientation", () =>
                {
                    PageOrientationType oldOri = pageSetup.Orientation;
                    pageSetup.Orientation = PageOrientationType.Landscape;
                    PageOrientationType newOri = pageSetup.Orientation;
                    return (oldOri.ToString(), newOri.ToString());
                });

                // Log PaperWidth change (indirectly via PaperSize)
                LogPageSetupChange(logPath, sheet.Name, "PaperWidth", () =>
                {
                    double oldWidth = pageSetup.PaperWidth;
                    // Setting PaperSize to A4 updates width/height automatically
                    pageSetup.PaperSize = PaperSizeType.PaperA4;
                    double newWidth = pageSetup.PaperWidth;
                    return (oldWidth.ToString("F2"), newWidth.ToString("F2"));
                });

                // Log PaperHeight change (indirectly via PaperSize)
                LogPageSetupChange(logPath, sheet.Name, "PaperHeight", () =>
                {
                    double oldHeight = pageSetup.PaperHeight;
                    pageSetup.PaperSize = PaperSizeType.PaperA4;
                    double newHeight = pageSetup.PaperHeight;
                    return (oldHeight.ToString("F2"), newHeight.ToString("F2"));
                });
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Log(logPath, $"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Log any unexpected exception
            Log(logPath, $"ERROR: {ex.GetType().Name} - {ex.Message}");
            Log(logPath, ex.StackTrace ?? string.Empty);
        }
        finally
        {
            Log(logPath, $"--- PageSetup change logging finished at {DateTime.Now} ---");
        }
    }

    // Simple helper to append a line to the log file with a timestamp
    static void Log(string logPath, string message)
    {
        string line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {message}{Environment.NewLine}";
        File.AppendAllText(logPath, line);
    }

    // Generic helper that performs a change action and logs the before/after values
    static void LogPageSetupChange(string logPath, string sheetName, string propertyName, Func<(string oldValue, string newValue)> changeAction)
    {
        try
        {
            var (oldVal, newVal) = changeAction();
            Log(logPath, $"Worksheet \"{sheetName}\": {propertyName} changed from \"{oldVal}\" to \"{newVal}\".");
        }
        catch (Exception ex)
        {
            Log(logPath, $"Worksheet \"{sheetName}\": FAILED to change {propertyName}. Exception: {ex.Message}");
        }
    }
}