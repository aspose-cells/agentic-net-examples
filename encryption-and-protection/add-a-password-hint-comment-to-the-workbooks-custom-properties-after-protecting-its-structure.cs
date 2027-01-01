// Title: Add a password hint as a custom document property after protecting an Excel workbook’s structure with Aspose.Cells for .NET (C#)
// Common Searches: how to insert a password hint into a protected Excel file using Aspose.Cells C# | Aspose.Cells C# add custom document property after workbook protection | store password hint in Excel workbook without unlocking it Aspose.Cells | protect workbook structure and add custom property with Aspose.Cells .NET | C# code example for adding a password hint to a protected workbook using Aspose.Cells
// Tags: custom document property for password hint Aspose.Cells | protect workbook structure using Aspose.Cells C# | Excel workbook password hint without opening file | Aspose.Cells add custom property after protection | C# store password hint in Excel workbook

using System;
using Aspose.Cells;

namespace AsposeCellsPasswordHintDemo
{
    // The example creates a new workbook, adds sample data, protects its structure and windows with a password, then inserts a custom document property named 'PasswordHint' that contains a hint, and finally saves the protected workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Optionally add some data to demonstrate the workbook is functional
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";
                sheet.Cells["A1"].PutValue("Sample Data");
                sheet.Cells["B1"].PutValue(12345);

                // Define the password that will protect the workbook's structure
                string workbookPassword = "Secret123";

                // Protect the workbook's structure (and windows) using the password.
                // ProtectionType.All protects both structure and windows.
                workbook.Protect(ProtectionType.All, workbookPassword);

                // Add a custom document property that serves as a password hint.
                // This property can be read without needing the password.
                string hintPropertyName = "PasswordHint";
                string hintPropertyValue = "Your password is the name of your first pet.";
                workbook.CustomDocumentProperties.Add(hintPropertyName, hintPropertyValue);

                // Save the protected workbook to a file.
                string outputPath = "ProtectedWorkbook_WithHint.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Workbook is protected with a password and contains a custom property '{hintPropertyName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
