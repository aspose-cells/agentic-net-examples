using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load the source workbook (replace with your actual file path)
        string sourcePath = "input.xlsx";
        Workbook sourceWorkbook = new Workbook(sourcePath);

        // Access the first worksheet (or change the index as needed)
        Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

        // Determine the last column that contains data in the header row (row 0)
        int lastColumnIndex = sourceSheet.Cells.MaxDataColumn; // zero‑based index

        // Create a new workbook that will hold only the header row
        Workbook headerOnlyWorkbook = new Workbook();
        Worksheet headerSheet = headerOnlyWorkbook.Worksheets[0];

        // Copy each header cell value from the source sheet to the new sheet
        for (int col = 0; col <= lastColumnIndex; col++)
        {
            // Read the value from the source header cell
            object headerValue = sourceSheet.Cells[0, col].Value;

            // Write the value to the corresponding cell in the new workbook
            headerSheet.Cells[0, col].PutValue(headerValue);
        }

        // Save the new workbook as CSV – it will contain only the header row
        string csvPath = "output.csv";
        headerOnlyWorkbook.Save(csvPath, SaveFormat.CSV);
    }
}