// Title: Protect an Excel worksheet using Aspose.Cells for C# while allowing edits only in the named range "EditableSection"
// Common Searches: Aspose.Cells C# protect worksheet but allow editing in a specific range | how to set an AllowEditRange with password in Aspose.Cells .NET | protect Excel sheet except cells A1:B10 using Aspose.Cells API | C# code to create a protected workbook with editable named range | Aspose.Cells example for worksheet protection with editable section
// Tags: Aspose.Cells protect worksheet AllowEditRange | C# set password for editable range in Excel | Aspose.Cells worksheet protection with editable area | AllowEditRanges API Aspose.Cells .NET | Excel workbook protection using Aspose.Cells C# | Define named editable range in protected Excel sheet

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, fills it with sample data, defines an AllowEditRange named "EditableSection" covering A1:B10 with a password, protects the entire worksheet using ProtectionType.All, and saves the file as ProtectedWorkbook.xlsx.
class Program
{
    static void Main()
    {
        const string outputPath = "ProtectedWorkbook.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // 2. Fill some sample data (optional, just to have content)
            Cells cells = sheet.Cells;
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // 3. Define the editable area (A1:B10) as an AllowEditRange
            // Rows and columns are zero‑based indexes.
            int startRow = 0;          // A1 row index
            int startColumn = 0;       // A1 column index
            int totalRows = 10;        // rows in A1:B10
            int totalColumns = 2;      // columns in A1:B10

            int protectRangeIndex = sheet.AllowEditRanges.Add(
                "EditableSection", startRow, startColumn, totalRows, totalColumns);
            ProtectedRange editableRange = sheet.AllowEditRanges[protectRangeIndex];
            editableRange.Password = "EditPwd123";

            // 4. Protect the worksheet (all cells except the defined editable range)
            sheet.Protect(ProtectionType.All);

            // 5. Save the workbook (ensure the directory exists)
            string directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("The worksheet is protected; only cells within the range A1:B10 are editable.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
