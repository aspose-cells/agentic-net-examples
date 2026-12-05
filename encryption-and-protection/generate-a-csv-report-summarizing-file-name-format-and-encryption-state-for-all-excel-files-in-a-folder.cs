// Title: Create a CSV report of Excel file names, formats, and encryption status using Aspose.Cells for .NET
// Common Searches: how to generate a CSV report of Excel files with format and encryption flag using Aspose.Cells in C# | detect password‑protected Excel workbooks in a folder with Aspose.Cells .NET | list all Excel files in a directory and export name, file type, and encryption status to CSV in C# | C# code to scan a folder for .xls .xlsx .xlsm .xlsb .ods and check if they require a password with Aspose.Cells | handle Aspose.Cells workbook load exceptions for encrypted spreadsheets in .NET
// Tags: Aspose.Cells encrypted workbook detection | C# generate CSV from Excel metadata | scan directory for Excel file formats | write‑protection password detection Aspose.Cells | export Excel file list to CSV .NET

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

// The sample program scans a given folder (or the current directory), filters files with Excel extensions (.xls, .xlsx, .xlsm, .xlsb, .ods), attempts to load each workbook with Aspose.Cells, and marks a file as encrypted when a write‑protection password is present or when loading throws a password‑related exception. It then writes a CSV file named ExcelFilesReport.csv containing three columns: FileName, Format, and IsEncrypted (Yes/No).
class Program
{
    // Supported Excel file extensions
    private static readonly HashSet<string> ExcelExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods"
    };

    static void Main(string[] args)
    {
        // Determine the target folder (first argument or current directory)
        string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

        if (!Directory.Exists(folderPath))
        {
            Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
            return;
        }

        Console.WriteLine($"Scanning folder: {folderPath}");
        var files = Directory.GetFiles(folderPath);
        var reportLines = new List<string>
        {
            "FileName,Format,IsEncrypted"
        };

        foreach (var filePath in files)
        {
            string extension = Path.GetExtension(filePath);
            if (!ExcelExtensions.Contains(extension))
                continue; // Skip non‑Excel files

            string fileName = Path.GetFileName(filePath);
            string format = extension.TrimStart('.').ToUpperInvariant();
            bool isEncrypted = false;

            try
            {
                // Attempt to load the workbook without a password
                var workbook = new Workbook(filePath);

                // Check for write‑protection password (does not prevent opening but indicates protection)
                if (!string.IsNullOrEmpty(workbook.Settings.WriteProtection?.Password))
                {
                    isEncrypted = true;
                }
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws an exception when a password is required to open the file
                // The exact error code may vary; we treat any exception that mentions "password" as encrypted
                if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    isEncrypted = true;
                }
                else
                {
                    // Unexpected error – report and continue
                    Console.WriteLine($"Warning: Could not process \"{fileName}\". Reason: {ex.Message}");
                    continue;
                }
            }
            catch (Exception ex)
            {
                // Any other unexpected exception
                Console.WriteLine($"Warning: Could not process \"{fileName}\". Reason: {ex.Message}");
                continue;
            }

            string encryptedFlag = isEncrypted ? "Yes" : "No";
            reportLines.Add($"{EscapeCsv(fileName)},{EscapeCsv(format)},{encryptedFlag}");
            Console.WriteLine($"Processed: {fileName} | Format: {format} | Encrypted: {encryptedFlag}");
        }

        // Write the CSV report
        string reportPath = Path.Combine(folderPath, "ExcelFilesReport.csv");
        try
        {
            File.WriteAllLines(reportPath, reportLines);
            Console.WriteLine($"\nReport generated successfully at: {reportPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error writing report file: {ex.Message}");
        }
    }

    // Helper to escape CSV fields that may contain commas or quotes
    private static string EscapeCsv(string field)
    {
        if (field.Contains(",") || field.Contains("\"") || field.Contains("\n"))
        {
            field = field.Replace("\"", "\"\"");
            return $"\"{field}\"";
        }
        return field;
    }
}
