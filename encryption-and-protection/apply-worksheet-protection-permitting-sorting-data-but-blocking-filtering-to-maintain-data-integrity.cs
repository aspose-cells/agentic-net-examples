// Title: Protect an Excel worksheet with Aspose.Cells for .NET: allow sorting while disabling AutoFilter
// Common Searches: Aspose.Cells C# protect worksheet allow sorting only | How to enable sorting on a protected sheet using Aspose.Cells .NET | Disable AutoFilter while worksheet is protected with Aspose.Cells | Set worksheet protection permissions AllowSorting true AllowFiltering false Aspose.Cells | C# example to protect Excel sheet and permit sorting but block filtering | Aspose.Cells protect worksheet with password and custom permissions
// Tags: worksheet protection allow sorting Aspose.Cells | disable autofilter on protected sheet .NET | password-protected worksheet Aspose.Cells | custom protection permissions C# | Aspose.Cells set AllowSorting true | Aspose.Cells set AllowFiltering false

using System;
using Aspose.Cells;

// The sample creates a workbook, adds data with a SUM formula, calculates it, and then applies worksheet protection that permits sorting but blocks AutoFilter. It also tightens other permissions, protects the sheet with a password, and saves the file as an XLSX document.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DataSheet";

            // Populate some sample data
            worksheet.Cells["A1"].PutValue("Product");
            worksheet.Cells["B1"].PutValue("Quantity");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(15);
            worksheet.Cells["A3"].PutValue("Banana");
            worksheet.Cells["B3"].PutValue(30);
            worksheet.Cells["A4"].PutValue("Total");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so the total is stored
            workbook.CalculateFormula();

            // Configure protection: allow sorting, block filtering
            Protection protection = worksheet.Protection;
            protection.AllowSorting = true;      // Enable sorting on a protected sheet
            protection.AllowFiltering = false;   // Disable AutoFilter usage
            // Optional: tighten other permissions
            protection.AllowEditingObject = false;
            protection.AllowEditingScenario = false;

            // Protect the worksheet with a password
            string password = "Secure123";
            worksheet.Protect(ProtectionType.All, password, null);

            // Save the workbook
            string outputPath = "ProtectedWorksheet.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Worksheet protection applied: Sorting allowed, Filtering blocked.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
