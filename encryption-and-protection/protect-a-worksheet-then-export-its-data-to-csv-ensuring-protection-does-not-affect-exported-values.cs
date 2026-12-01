// Title: Protect an Excel worksheet with a password and export it to CSV using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells protect worksheet with password before saving as CSV | Export a password‑protected Excel sheet to CSV using Aspose.Cells .NET | How to keep worksheet protection while converting to CSV in Aspose.Cells | Set active worksheet and save to CSV after applying ProtectionType.All in Aspose.Cells | Aspose.Cells SaveFormat.Csv example for protected worksheet
// Tags: worksheet protection with Protect method Aspose.Cells | protected sheet CSV conversion Aspose.Cells | ProtectionType.All usage C# Aspose.Cells | SaveFormat.Csv conversion from Excel Aspose.Cells | set active sheet index before saving Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads or creates an Excel workbook, applies full protection to the first worksheet using Protect(ProtectionType.All) with a password, makes that sheet the active one, and then saves it as a CSV file via SaveFormat.Csv, demonstrating that protection does not interfere with the exported data.
class Program
{
    static void Main()
    {
        // Paths for input Excel file and output CSV file
        string inputPath = "Sample.xlsx";
        string csvPath = "ProtectedSheet.csv";

        Workbook workbook = null;

        // Load existing workbook if it exists; otherwise create a new one with sample data
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook and populate it with sample data
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "DataSheet";

            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("Score");
            ws.Cells["A2"].PutValue("Alice");
            ws.Cells["B2"].PutValue(85);
            ws.Cells["A3"].PutValue("Bob");
            ws.Cells["B3"].PutValue(92);
            ws.Cells["A4"].PutValue("Charlie");
            ws.Cells["B4"].PutValue(78);

            // Save the newly created workbook for reference (optional)
            try
            {
                workbook.Save(inputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created sample workbook and saved to '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving sample workbook: {ex.Message}");
                return;
            }
        }

        // Protect the first worksheet with a password
        Worksheet worksheet = workbook.Worksheets[0];
        string password = "Secret123";

        try
        {
            // Protect all aspects of the worksheet
            worksheet.Protect(ProtectionType.All, password, null);
            Console.WriteLine($"Worksheet '{worksheet.Name}' protected with password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error protecting worksheet: {ex.Message}");
            return;
        }

        // Ensure the protected worksheet is the active sheet before exporting
        workbook.Worksheets.ActiveSheetIndex = worksheet.Index;

        // Export the protected worksheet to CSV
        try
        {
            workbook.Save(csvPath, SaveFormat.Csv);
            Console.WriteLine($"Protected worksheet exported to CSV at '{csvPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error exporting to CSV: {ex.Message}");
            return;
        }

        // Verify CSV content (optional preview)
        if (File.Exists(csvPath))
        {
            Console.WriteLine("\nCSV content preview:");
            try
            {
                foreach (string line in File.ReadLines(csvPath))
                {
                    Console.WriteLine(line);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading CSV file: {ex.Message}");
            }
        }
        else
        {
            Console.WriteLine("CSV file was not created.");
        }
    }
}
