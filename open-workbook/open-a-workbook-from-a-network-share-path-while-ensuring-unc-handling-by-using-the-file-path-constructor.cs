// Title: Load an Excel workbook from a UNC network share using Aspose.Cells Workbook constructor in C#
// Common Searches: C# Aspose.Cells open Excel file from UNC path | How to read a workbook located on a network share with Aspose.Cells | Aspose.Cells Workbook constructor with UNC network path example | Handling FileNotFoundException when loading Excel from \\Server\Share using Aspose.Cells | Access permissions for Excel files on UNC share with Aspose.Cells in C#
// Tags: Aspose.Cells load workbook from UNC path | Workbook constructor file path UNC handling | C# read Excel from network share | FileNotFoundException handling Aspose.Cells | UnauthorizedAccessException Aspose.Cells network share

using System;
using System.IO;
using Aspose.Cells;

// The sample code optionally loads an Aspose.Cells license, validates a UNC network share path, and creates a Workbook instance using the file‑path constructor, which natively supports UNC locations. It then reports worksheet count, the first sheet name, and cell A1 value while gracefully handling FileNotFoundException, UnauthorizedAccessException, and other runtime errors.
class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. OPTIONAL: Load Aspose.Cells license if you have one.
        //    This prevents evaluation watermarks.
        // -----------------------------------------------------------------
        try
        {
            string licensePath = @"C:\Licenses\Aspose.Cells.lic";
            if (File.Exists(licensePath))
            {
                License license = new License();
                license.SetLicense(licensePath);
                Console.WriteLine("Aspose.Cells license loaded successfully.");
            }
            else
            {
                Console.WriteLine("License file not found; running in evaluation mode.");
            }
        }
        catch (Exception licEx)
        {
            Console.WriteLine($"License loading failed: {licEx.Message}");
        }

        // -----------------------------------------------------------------
        // 2. Define the UNC path to the Excel workbook.
        //    Example: \\ServerName\ShareName\Folder\Sample.xlsx
        // -----------------------------------------------------------------
        string uncPath = @"\\ServerName\ShareName\Folder\Sample.xlsx";

        // Validate that the path is a rooted UNC path.
        if (!Path.IsPathRooted(uncPath) || !uncPath.StartsWith(@"\\"))
        {
            Console.WriteLine("The provided path is not a valid UNC path.");
            return;
        }

        // -----------------------------------------------------------------
        // 3. Open the workbook using the file‑path constructor.
        //    The constructor internally handles UNC paths.
        // -----------------------------------------------------------------
        try
        {
            Workbook workbook = new Workbook(uncPath);

            Console.WriteLine($"Workbook successfully opened from UNC path: {uncPath}");
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

            if (workbook.Worksheets.Count > 0)
            {
                Worksheet firstSheet = workbook.Worksheets[0];
                Console.WriteLine($"First worksheet name: {firstSheet.Name}");

                // Read a sample cell (A1) if it exists.
                var cell = firstSheet.Cells["A1"];
                string cellValue = cell?.Value?.ToString() ?? "null";
                Console.WriteLine($"Cell A1 value: {cellValue}");
            }
        }
        catch (FileNotFoundException fnfEx)
        {
            Console.WriteLine($"File not found at UNC location: {uncPath}");
            Console.WriteLine($"Details: {fnfEx.Message}");
        }
        catch (UnauthorizedAccessException uaEx)
        {
            Console.WriteLine("Access denied to the UNC location. Verify permissions.");
            Console.WriteLine($"Details: {uaEx.Message}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred while opening the workbook:");
            Console.WriteLine(ex.ToString());
        }
    }
}
