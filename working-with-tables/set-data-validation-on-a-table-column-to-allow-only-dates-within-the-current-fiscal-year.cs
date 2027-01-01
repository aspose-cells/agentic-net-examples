using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Prepare sample data and a table (ListObject) in column A
            // ------------------------------------------------------------
            // Header
            worksheet.Cells["A1"].PutValue("Fiscal Date");

            // Fill some example dates (optional)
            worksheet.Cells["A2"].PutValue(DateTime.Now.AddDays(-10));
            worksheet.Cells["A3"].PutValue(DateTime.Now);
            worksheet.Cells["A4"].PutValue(DateTime.Now.AddDays(30));

            // Define a table that spans rows 1‑100 in column A
            // Parameters: firstRow, firstColumn, totalRows, totalColumns, showHeader
            int tableIndex = worksheet.ListObjects.Add(0, 0, 100, 1, true);
            ListObject table = worksheet.ListObjects[tableIndex];
            table.DisplayName = "FiscalDates";

            // ------------------------------------------------------------
            // 2. Determine the current fiscal year range (starts July 1)
            // ------------------------------------------------------------
            DateTime now = DateTime.Now;
            int fiscalStartYear = now.Month >= 7 ? now.Year : now.Year - 1;
            DateTime fiscalStart = new DateTime(fiscalStartYear, 7, 1);
            DateTime fiscalEnd = fiscalStart.AddYears(1).AddDays(-1); // June 30 of the next year

            // Convert dates to Excel serial numbers (OA Date) as strings
            string startSerial = fiscalStart.ToOADate().ToString(CultureInfo.InvariantCulture);
            string endSerial   = fiscalEnd.ToOADate().ToString(CultureInfo.InvariantCulture);

            // ------------------------------------------------------------
            // 3. Apply data validation to the table's date column
            // ------------------------------------------------------------
            // Validation area covers the data range of the table (excluding header)
            int startRow = table.DataRange.FirstRow;
            int startColumn = table.DataRange.FirstColumn;
            int endRow = startRow + table.DataRange.RowCount - 1;
            int endColumn = startColumn + table.DataRange.ColumnCount - 1;

            CellArea validationArea = CellArea.CreateCellArea(startRow, startColumn, endRow, endColumn);

            // Add a new validation rule
            int validationIndex = worksheet.Validations.Add(validationArea);
            Validation validation = worksheet.Validations[validationIndex];

            // Configure the validation to allow only dates within the fiscal year
            validation.Type = ValidationType.Date;
            validation.Operator = OperatorType.Between;
            validation.Formula1 = startSerial; // start date
            validation.Formula2 = endSerial;   // end date

            // Optional user messages
            validation.ShowInput = true;
            validation.InputTitle = "Fiscal Year Date";
            validation.InputMessage = $"Enter a date between {fiscalStart:yyyy-MM-dd} and {fiscalEnd:yyyy-MM-dd}.";

            validation.ShowError = true;
            validation.ErrorTitle = "Invalid Date";
            validation.ErrorMessage = "The entered date is outside the current fiscal year.";

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "FiscalDateValidation.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}