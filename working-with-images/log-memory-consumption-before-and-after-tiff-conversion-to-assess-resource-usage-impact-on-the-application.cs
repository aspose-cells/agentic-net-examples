using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // For ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsMemoryLogging
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input workbook path
                string inputPath = GetInputWorkbookPath(args);
                Console.WriteLine($"Using workbook: {inputPath}");

                // Determine output TIFF base path
                string outputBasePath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(inputPath) + ".tiff");

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputBasePath) ?? Directory.GetCurrentDirectory();
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Log memory before any processing
                LogMemory("Start of program");

                // Load workbook (guard against missing file)
                LogMemory("Before loading workbook");
                if (!File.Exists(inputPath))
                {
                    throw new FileNotFoundException("Input workbook not found.", inputPath);
                }
                Workbook workbook = new Workbook(inputPath);
                LogMemory("After loading workbook");

                // Prepare rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render each worksheet to a separate TIFF file
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetOutput = Path.Combine(
                        outputDir,
                        $"{Path.GetFileNameWithoutExtension(outputBasePath)}_Sheet{i + 1}.tiff");

                    try
                    {
                        LogMemory($"Before rendering sheet {i + 1}");
                        SheetRender renderer = new SheetRender(sheet, options);
                        renderer.ToTiff(sheetOutput);
                        LogMemory($"After rendering sheet {i + 1}");

                        Console.WriteLine($"Sheet {i + 1} rendered to TIFF: {sheetOutput}");
                    }
                    catch (Exception renderEx)
                    {
                        Console.Error.WriteLine($"Error rendering sheet {i + 1}: {renderEx.Message}");
                    }
                }

                // Final memory log
                LogMemory("End of program");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Returns a valid workbook path: either the first command‑line argument (if it exists) or a generated sample workbook.
        /// </summary>
        private static string GetInputWorkbookPath(string[] args)
        {
            if (args.Length > 0 && File.Exists(args[0]))
            {
                return args[0];
            }

            // No valid input supplied – create a sample workbook in memory
            string samplePath = CreateSampleWorkbook();
            Console.WriteLine($"No valid input file provided. Created sample workbook at: {samplePath}");
            return samplePath;
        }

        /// <summary>
        /// Creates a simple workbook with sample data and saves it to a temporary file.
        /// Returns the full path of the created file.
        /// </summary>
        private static string CreateSampleWorkbook()
        {
            string tempFile = Path.Combine(Path.GetTempPath(), $"Sample_{Guid.NewGuid():N}.xlsx");
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate with enough rows to make the TIFF rendering non‑trivial
            for (int row = 0; row < 200; row++)
            {
                cells[row, 0].PutValue($"Row {row + 1}");
                cells[row, 1].PutValue(DateTime.Now.AddDays(row).ToShortDateString());
                cells[row, 2].PutValue(row * 3.1415);
            }

            // Apply a simple style to header row
            Style style = wb.CreateStyle();
            style.Font.Name = "Arial";
            style.Font.Size = 10;
            style.Font.IsBold = true;
            cells[0, 0].SetStyle(style);
            cells[0, 1].SetStyle(style);
            cells[0, 2].SetStyle(style);

            wb.Save(tempFile, SaveFormat.Xlsx);
            return tempFile;
        }

        /// <summary>
        /// Logs the current process memory usage and GC memory to the console.
        /// </summary>
        private static void LogMemory(string stage)
        {
            Process proc = Process.GetCurrentProcess();
            long workingSet = proc.WorkingSet64;
            long privateMem = proc.PrivateMemorySize64;
            long gcMem = GC.GetTotalMemory(forceFullCollection: false);

            Console.WriteLine($"[Memory] {stage}");
            Console.WriteLine($"    Working Set (RSS)   : {FormatBytes(workingSet)}");
            Console.WriteLine($"    Private Memory      : {FormatBytes(privateMem)}");
            Console.WriteLine($"    Managed Heap (GC)   : {FormatBytes(gcMem)}");
            Console.WriteLine();
        }

        private static string FormatBytes(long bytes)
        {
            const double KB = 1024.0;
            const double MB = KB * 1024.0;
            const double GB = MB * 1024.0;

            if (bytes >= GB) return $"{bytes / GB:F2} GB";
            if (bytes >= MB) return $"{bytes / MB:F2} MB";
            if (bytes >= KB) return $"{bytes / KB:F2} KB";
            return $"{bytes} B";
        }
    }
}