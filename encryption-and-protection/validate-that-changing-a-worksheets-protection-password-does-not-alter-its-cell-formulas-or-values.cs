using System;
using System.Collections.Generic;
using Aspose.Cells;

class WorksheetProtectionValidation
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with values and a formula
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].Formula = "=A1+A2";

            // Calculate formulas so that values are materialized
            workbook.CalculateFormula();

            // Protect the worksheet with an initial password.
            // The overload requires oldPassword and newPassword; for first protection oldPassword is empty.
            sheet.Protect(ProtectionType.All, "", "oldPass");

            // Capture current cell formulas and values for later comparison
            var originalData = new Dictionary<string, (string Formula, object Value)>();
            Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

            int startRow = usedRange.FirstRow;
            int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
            int startCol = usedRange.FirstColumn;
            int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    // Store only cells that have a value or formula
                    if (cell.Type != CellValueType.IsNull)
                    {
                        string address = cell.Name;
                        string formula = cell.IsFormula ? cell.Formula : string.Empty;
                        object value = cell.Value;
                        originalData[address] = (formula, value);
                    }
                }
            }

            // Change the protection password: unprotect with old password, then protect with new password
            sheet.Unprotect("oldPass");
            sheet.Protect(ProtectionType.All, "", "newPass");

            // Verify that formulas and values remain unchanged after password change
            bool isUnchanged = true;
            foreach (var kvp in originalData)
            {
                string address = kvp.Key;
                Cell cell = sheet.Cells[address];
                string currentFormula = cell.IsFormula ? cell.Formula : string.Empty;
                object currentValue = cell.Value;

                if (currentFormula != kvp.Value.Formula ||
                    !object.Equals(currentValue, kvp.Value.Value))
                {
                    isUnchanged = false;
                    Console.WriteLine($"Cell {address} changed. Original Formula: '{kvp.Value.Formula}', Current Formula: '{currentFormula}'. Original Value: {kvp.Value.Value}, Current Value: {currentValue}");
                }
            }

            if (isUnchanged)
            {
                Console.WriteLine("Validation passed: Changing the worksheet protection password did not alter any cell formulas or values.");
            }
            else
            {
                Console.WriteLine("Validation failed: Some cell formulas or values were altered after changing the password.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}