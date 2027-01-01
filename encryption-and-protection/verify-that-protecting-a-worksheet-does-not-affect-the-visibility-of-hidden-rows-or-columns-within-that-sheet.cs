using System;
using Aspose.Cells;

namespace WorksheetProtectionVisibilityCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate some data for visual reference (optional)
                sheet.Cells["A1"].PutValue("Visible Row");
                sheet.Cells["A2"].PutValue("Hidden Row");
                sheet.Cells["A3"].PutValue("Visible Row");
                sheet.Cells["B1"].PutValue("Visible Column");
                sheet.Cells["C1"].PutValue("Hidden Column");
                sheet.Cells["D1"].PutValue("Visible Column");

                // Hide row 1 (zero‑based index, i.e., second row) and column 2 (third column)
                int hiddenRowIndex = 1;   // Row 2 in Excel UI
                int hiddenColumnIndex = 2; // Column C in Excel UI

                sheet.Cells.HideRow(hiddenRowIndex);
                sheet.Cells.HideColumn(hiddenColumnIndex);

                // Verify that rows/columns are hidden before protection
                bool rowHiddenBefore = sheet.Cells.Rows[hiddenRowIndex].IsHidden;
                bool columnHiddenBefore = sheet.Cells.Columns[hiddenColumnIndex].IsHidden;
                Console.WriteLine($"Before protection: Row {hiddenRowIndex + 1} hidden = {rowHiddenBefore}");
                Console.WriteLine($"Before protection: Column {(char)('A' + hiddenColumnIndex)} hidden = {columnHiddenBefore}");

                // Protect the worksheet (no password, protect all aspects)
                sheet.Protect(ProtectionType.All);

                // After protection, check visibility again
                bool rowHiddenAfter = sheet.Cells.Rows[hiddenRowIndex].IsHidden;
                bool columnHiddenAfter = sheet.Cells.Columns[hiddenColumnIndex].IsHidden;
                Console.WriteLine($"After protection: Row {hiddenRowIndex + 1} hidden = {rowHiddenAfter}");
                Console.WriteLine($"After protection: Column {(char)('A' + hiddenColumnIndex)} hidden = {columnHiddenAfter}");

                // Validate that protection did not change visibility
                if (rowHiddenBefore == rowHiddenAfter && columnHiddenBefore == columnHiddenAfter)
                {
                    Console.WriteLine("SUCCESS: Protecting the worksheet did NOT affect hidden rows/columns.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Visibility of hidden rows/columns changed after protection.");
                }

                // Save the workbook for manual inspection (optional)
                string outputPath = "ProtectedSheet.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}