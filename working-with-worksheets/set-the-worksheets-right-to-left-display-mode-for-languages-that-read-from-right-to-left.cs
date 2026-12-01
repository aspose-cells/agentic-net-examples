// Title: Set worksheet right-to-left display mode using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to enable right-to-left view for a worksheet | set Worksheet.DisplayRightToLeft property in Aspose.Cells example | save Excel file with RTL orientation using Aspose.Cells .NET | verify right-to-left setting persists after saving workbook in Aspose.Cells | C# code to display Arabic text in Excel sheet with Aspose.Cells
// Tags: Worksheet.DisplayRightToLeft property Aspose.Cells | activate RTL display mode for worksheet | right-to-left orientation for XLSX using Aspose | persist worksheet direction on workbook save | configure Excel sheet display direction C#

using System;
using Aspose.Cells;

namespace SetWorksheetRightToLeft
{
    // The example creates a new workbook, accesses the first worksheet, sets its DisplayRightToLeft flag to true, writes sample cells, saves the workbook as an .xlsx file, reloads it to confirm the RTL setting is retained, and outputs the result.
    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the worksheet to be displayed from right to left
                worksheet.DisplayRightToLeft = true;

                // Optional: write a sample text to demonstrate the direction
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue("Left-to-Right Sample");
                cells["Z1"].PutValue("Right-to-Left Sample");

                // Save the workbook to a file
                string outputPath = "RightToLeftDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // Reload the workbook to verify that the property persisted
                Workbook reloaded = new Workbook(outputPath);
                bool isRtl = reloaded.Worksheets[0].DisplayRightToLeft;
                Console.WriteLine($"Worksheet DisplayRightToLeft flag after reload: {isRtl}");

                // Indicate success
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                return 0;
            }
            catch (Exception ex)
            {
                // Output any errors that occur
                Console.Error.WriteLine("An error occurred while setting the worksheet display mode:");
                Console.Error.WriteLine(ex.ToString());
                return 1;
            }
        }
    }
}
