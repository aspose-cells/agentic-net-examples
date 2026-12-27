// Title: C# console utility to read and display Excel workbook encryption, write‑protection, worksheet protection, and ODS cell field metadata using Aspose.Cells
// Common Searches: how to retrieve workbook encryption flags and password status with Aspose.Cells in C# | Aspose.Cells C# example to list worksheet protection settings and protected ranges | read ODS specific cell fields metadata from an Excel file using Aspose.Cells .NET | C# program to detect if an Excel file is password protected and prompt for password with Aspose.Cells | extract Excel file protection details (open, write, sheet) using Aspose.Cells LoadOptions
// Tags: Aspose.Cells read workbook encryption metadata | C# extract Excel password protection Aspose.Cells | Aspose.Cells worksheet protection status | Aspose.Cells list protected ranges C# | Aspose.Cells ODS cell fields extraction

using System;
using System.IO;
using Aspose.Cells;

// A C# console application that loads an Excel file with Aspose.Cells, prompts for a password when needed, and prints encryption flags, workbook open/write‑protection status, each worksheet's protection state and passwords, any protected ranges with their passwords, and, for ODS files, detailed ODS cell field information.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Program.exe <excel-file-path>");
                return;
            }

            string filePath = args[0];
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found -> {filePath}");
                return;
            }

            Workbook workbook = null;
            LoadOptions loadOptions = new LoadOptions();

            // Attempt to load without a password
            try
            {
                workbook = new Workbook(filePath, loadOptions);
            }
            catch (CellsException)
            {
                // Workbook may be password protected
                Console.WriteLine("The workbook appears to be password protected.");
                Console.Write("Enter password: ");
                string pwd = Console.ReadLine();

                loadOptions.Password = pwd;
                try
                {
                    workbook = new Workbook(filePath, loadOptions);
                }
                catch (Exception innerEx)
                {
                    Console.WriteLine($"Failed to open workbook with provided password: {innerEx.Message}");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open workbook: {ex.Message}");
                return;
            }

            // At this point the workbook is loaded
            Console.WriteLine("=== Encryption Metadata ===");
            Console.WriteLine($"File: {filePath}");
            Console.WriteLine($"IsEncrypted (WorkbookSettings.IsEncrypted): {workbook.Settings.IsEncrypted}");
            Console.WriteLine($"IsDefaultEncrypted (WorkbookSettings.IsDefaultEncrypted): {workbook.Settings.IsDefaultEncrypted}");

            // Workbook opening password (if set via Settings.Password)
            bool hasOpenPassword = !string.IsNullOrEmpty(workbook.Settings.Password);
            Console.WriteLine($"Workbook opening password set: {hasOpenPassword}");

            // Write protection password (prevents modification)
            var writeProtection = workbook.Settings.WriteProtection;
            bool hasWriteProtectionPassword = writeProtection != null && !string.IsNullOrEmpty(writeProtection.Password);
            Console.WriteLine($"Write protection password set: {hasWriteProtectionPassword}");

            // Worksheet protection details
            Console.WriteLine("\n--- Worksheet Protection ---");
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet ws = workbook.Worksheets[i];
                bool isProtected = ws.IsProtected; // Worksheet-level protection flag
                var protection = ws.Protection;
                bool hasWsPassword = protection != null && !string.IsNullOrEmpty(protection.Password);
                Console.WriteLine($"Worksheet \"{ws.Name}\":");
                Console.WriteLine($"  Protected: {isProtected}");
                Console.WriteLine($"  Protection password set: {hasWsPassword}");
            }

            // Protected ranges (if any)
            Console.WriteLine("\n--- Protected Ranges ---");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                var ranges = ws.AllowEditRanges;
                if (ranges == null || ranges.Count == 0) continue;

                Console.WriteLine($"Worksheet \"{ws.Name}\" has {ranges.Count} protected range(s):");
                foreach (ProtectedRange range in ranges)
                {
                    bool hasRangePassword = !string.IsNullOrEmpty(range.Password);
                    Console.WriteLine($"  Range \"{range.Name}\": Password set = {hasRangePassword}");
                }
            }

            // ODS specific fields (if the file is ODS)
            if (workbook.FileFormat == FileFormatType.Ods)
            {
                Console.WriteLine("\n--- ODS Cell Fields ---");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    var odsFields = ws.Cells.OdsCellFields;
                    if (odsFields == null || odsFields.Count == 0) continue;

                    Console.WriteLine($"Worksheet \"{ws.Name}\" ODS fields count: {odsFields.Count}");
                    foreach (var field in odsFields)
                    {
                        Console.WriteLine($"  Row={field.Row}, Column={field.Column}, Type={field.FieldType}, CustomFormat={field.CustomFormat ?? "None"}");
                    }
                }
            }

            Console.WriteLine("\nMetadata extraction completed.");
        }
        catch (Exception unexpectedEx)
        {
            Console.WriteLine($"An unexpected error occurred: {unexpectedEx.Message}");
        }
    }
}
