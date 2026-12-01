// Title: How to lock rows 20‑25 in an Excel worksheet with a password using Aspose.Cells C# EntireRow range
// Common Searches: C# Aspose.Cells lock rows 20 to 25 with password | protect specific rows in Excel using EntireRow property Aspose.Cells | apply locked style to a range of rows and protect worksheet in C# | Aspose.Cells protect worksheet rows with password example | select rows via CreateRange and EntireRow in Aspose.Cells C#
// Tags: Aspose.Cells EntireRow range | locked style application C# | worksheet protection password Aspose.Cells | protect specific rows Excel C# | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace ProtectRowsExample
{
    // The example creates a new workbook, fills it with sample data, selects rows 20‑25 using the EntireRow property, applies a locked style to those rows, protects the worksheet with a password via ProtectionType.All, and saves the file as ProtectedRows.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // OPTIONAL: Fill some data to visualize the protection
                for (int row = 0; row < 30; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Select rows 20 through 25 using the EntireRow property
                Aspose.Cells.Range rows20to25 = sheet.Cells.CreateRange("A20:A25").EntireRow;

                // Create a style with the Locked property set to true
                Style lockedStyle = workbook.CreateStyle();
                lockedStyle.IsLocked = true;

                // Apply the locked style to the selected rows
                StyleFlag styleFlag = new StyleFlag();
                styleFlag.All = true; // Apply all style attributes (including locked)
                rows20to25.ApplyStyle(lockedStyle, styleFlag);

                // Protect the worksheet with a password
                string password = "MySecretPassword";
                sheet.Protect(ProtectionType.All, password, null);

                // Save the workbook
                string outputPath = "ProtectedRows.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'. Rows 20-25 are now protected with password '{password}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
