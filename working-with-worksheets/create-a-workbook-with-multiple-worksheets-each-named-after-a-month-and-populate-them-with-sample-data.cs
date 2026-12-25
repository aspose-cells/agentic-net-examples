using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMonthWorkbook
{
    class Program
    {
        static void Main(string[] args)
        {
            // Array of month names
            string[] months = new string[]
            {
                "January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November", "December"
            };

            Workbook workbook = null;
            try
            {
                // Create a new empty workbook (default format is Xlsx)
                workbook = new Workbook();

                // Rename the default worksheet to the first month and populate it
                Worksheet firstSheet = workbook.Worksheets[0];
                firstSheet.Name = months[0];
                PopulateWorksheet(firstSheet, months[0]);

                // Add remaining months as new worksheets
                for (int i = 1; i < months.Length; i++)
                {
                    // Add a new worksheet; Add() returns the index of the new sheet
                    int newSheetIndex = workbook.Worksheets.Add();
                    Worksheet ws = workbook.Worksheets[newSheetIndex];
                    ws.Name = months[i];
                    PopulateWorksheet(ws, months[i]);
                }

                // Save the workbook to a file
                string outputPath = "MonthsWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully created and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
            finally
            {
                // Release resources
                workbook?.Dispose();
            }
        }

        /// <summary>
        /// Populates a worksheet with simple sample data.
        /// The sample data consists of a header row and a few rows of dummy values.
        /// </summary>
        /// <param name="worksheet">The worksheet to populate.</param>
        /// <param name="monthName">Name of the month (used for sample values).</param>
        private static void PopulateWorksheet(Worksheet worksheet, string monthName)
        {
            Cells cells = worksheet.Cells;

            // Header
            cells["A1"].PutValue("Day");
            cells["B1"].PutValue($"{monthName} Value");

            // Sample rows (Day 1 to 5)
            for (int day = 1; day <= 5; day++)
            {
                int rowIndex = day; // Row index is zero‑based; row 0 is header, so start at row 1
                cells[rowIndex, 0].PutValue($"Day {day}");
                cells[rowIndex, 1].PutValue(day * 10); // Simple numeric value
            }

            // Auto‑fit columns for better appearance
            worksheet.AutoFitColumns();
        }
    }
}