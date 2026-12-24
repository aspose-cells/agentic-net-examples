using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Checks whether the given XLSX package contains any *.bin files (commonly printer‑settings files).
    /// </summary>
    /// <param name="xlsxPath">Full path to the XLSX file.</param>
    /// <returns>True if a .bin entry is found; otherwise false.</returns>
    private static bool ContainsPrinterBin(string xlsxPath)
    {
        if (!File.Exists(xlsxPath))
            throw new FileNotFoundException("The XLSX file was not found.", xlsxPath);

        using (FileStream fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
        {
            foreach (ZipArchiveEntry entry in zip.Entries)
            {
                // Printer‑settings files are typically stored as *.bin inside the package.
                if (entry.FullName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
        }
        return false;
    }

    /// <summary>
    /// Removes common printer‑related settings from each worksheet.
    /// This is a best‑effort cleanup; Aspose.Cells does not expose a single “remove printer settings” call.
    /// </summary>
    /// <param name="workbook">The workbook to clean.</param>
    private static void CleanPrinterSettings(Workbook workbook)
    {
        foreach (Worksheet ws in workbook.Worksheets)
        {
            try
            {
                // Reset page‑setup properties to typical defaults.
                ws.PageSetup.Orientation = PageOrientationType.Portrait;
                ws.PageSetup.PaperSize = PaperSizeType.PaperA4;

                // Clear any custom print options that might be stored.
                ws.PageSetup.PrintArea = string.Empty;
                ws.PageSetup.PrintTitleRows = string.Empty;
                ws.PageSetup.PrintTitleColumns = string.Empty;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to clean printer settings for worksheet \"{ws.Name}\": {ex.Message}");
            }
        }
    }

    static void Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputXlsxPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook (any supported format).
            Workbook workbook = new Workbook(inputPath);

            // Perform cleanup of printer‑related settings.
            CleanPrinterSettings(workbook);

            // Save the cleaned workbook as XLSX.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");

            // Verify that no printer‑settings .bin files are present inside the XLSX package.
            bool hasBin = ContainsPrinterBin(outputPath);
            if (hasBin)
            {
                Console.WriteLine("Warning: The saved XLSX package contains .bin files (possible printer‑settings).");
            }
            else
            {
                Console.WriteLine("Success: No .bin files were found inside the XLSX package.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}