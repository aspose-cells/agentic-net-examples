// Title: Measure the size increase of an Excel .xlsx workbook after applying password protection with Aspose.Cells for .NET
// Common Searches: how to get file size of an Excel workbook before and after password encryption using Aspose.Cells C# | Aspose.Cells calculate encryption overhead for .xlsx files in .NET | C# compare unencrypted and encrypted workbook sizes with Aspose.Cells | determine size difference of password‑protected Excel file using Aspose.Cells API | measure .xlsx file size growth after setting Workbook.Settings.Password in C#
// Tags: Aspose.Cells workbook encryption size impact | C# calculate .xlsx file size increase | Aspose.Cells password protection file size comparison | measure encryption overhead Aspose.Cells .NET | retrieve Excel workbook file size C#

using System;
using System.IO;
using Aspose.Cells;

// The example creates a simple workbook, saves it as an unencrypted .xlsx file, then enables encryption by assigning a password to Workbook.Settings.Password and saves a second copy. It reads the file sizes of both versions, formats the sizes, computes the percentage increase caused by encryption, and writes the results to the console. Helper methods handle safe file deletion and size retrieval.
class Program
{
    static void Main()
    {
        // Paths for the temporary files
        string unencryptedPath = "unencrypted.xlsx";
        string encryptedPath = "encrypted.xlsx";

        // Ensure any previous files are removed
        TryDeleteFile(unencryptedPath);
        TryDeleteFile(encryptedPath);

        // -------------------------------------------------
        // 1. Create a simple workbook and save unencrypted
        // -------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Populate some data to make the file non‑trivial
        sheet.Cells["A1"].PutValue("Item");
        sheet.Cells["B1"].PutValue("Quantity");
        sheet.Cells["A2"].PutValue("Apple");
        sheet.Cells["B2"].PutValue(120);
        sheet.Cells["A3"].PutValue("Banana");
        sheet.Cells["B3"].PutValue(85);
        sheet.Cells["A4"].PutValue("Total");
        sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

        // Calculate formulas so the result is stored
        workbook.CalculateFormula();

        // Save the unencrypted workbook
        workbook.Save(unencryptedPath, SaveFormat.Xlsx);
        Console.WriteLine($"Unencrypted workbook saved to '{unencryptedPath}'.");

        // -------------------------------------------------
        // 2. Apply password protection (encryption) and save
        // -------------------------------------------------
        // The Password property of WorkbookSettings triggers encryption when saving
        workbook.Settings.Password = "StrongPassword123!";
        workbook.Save(encryptedPath, SaveFormat.Xlsx);
        Console.WriteLine($"Encrypted workbook saved to '{encryptedPath}'.");

        // -------------------------------------------------
        // 3. Compare file sizes
        // -------------------------------------------------
        long unencryptedSize = GetFileSize(unencryptedPath);
        long encryptedSize = GetFileSize(encryptedPath);

        Console.WriteLine();
        Console.WriteLine("File size comparison:");
        Console.WriteLine($"  Unencrypted: {FormatSize(unencryptedSize)} ({unencryptedSize} bytes)");
        Console.WriteLine($"  Encrypted  : {FormatSize(encryptedSize)} ({encryptedSize} bytes)");

        if (unencryptedSize > 0)
        {
            double increasePercent = ((double)(encryptedSize - unencryptedSize) / unencryptedSize) * 100;
            Console.WriteLine($"  Size increase due to encryption: {increasePercent:F2}%");
        }
        else
        {
            Console.WriteLine("  Unable to compute percentage increase (unencrypted size is zero).");
        }

        // Clean up resources
        workbook.Dispose();

        // Optionally keep the files for manual inspection; comment out the lines below if you want them deleted automatically
        // TryDeleteFile(unencryptedPath);
        // TryDeleteFile(encryptedPath);
    }

    static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path))
                File.Delete(path);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Warning: Could not delete file '{path}'. {ex.Message}");
        }
    }

    static long GetFileSize(string path)
    {
        try
        {
            return new FileInfo(path).Length;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error retrieving size for '{path}': {ex.Message}");
            return 0;
        }
    }

    static string FormatSize(long bytes)
    {
        const long KB = 1024;
        const long MB = KB * 1024;
        const long GB = MB * 1024;

        if (bytes >= GB) return $"{(double)bytes / GB:F2} GB";
        if (bytes >= MB) return $"{(double)bytes / MB:F2} MB";
        if (bytes >= KB) return $"{(double)bytes / KB:F2} KB";
        return $"{bytes} B";
    }
}
