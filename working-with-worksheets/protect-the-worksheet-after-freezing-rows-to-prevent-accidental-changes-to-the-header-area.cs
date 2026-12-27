using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionExample
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage: WorksheetProtectionExample.exe <inputFilePath> <outputFilePath>
        /// If the input file does not exist, a new workbook will be created.
        /// The program freezes the first two rows of the first worksheet
        /// and then protects the worksheet to prevent accidental changes
        /// to the header area.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: WorksheetProtectionExample.exe <inputFilePath> <outputFilePath>");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook.");
                    workbook = new Workbook(); // creates a default workbook with one worksheet
                }

                // Access the first worksheet (index 0)
                Worksheet sheet = workbook.Worksheets[0];

                // OPTIONAL: Add some sample data to demonstrate the header rows
                sheet.Cells["A1"].PutValue("Header 1");
                sheet.Cells["B1"].PutValue("Header 2");
                sheet.Cells["A2"].PutValue("SubHeader 1");
                sheet.Cells["B2"].PutValue("SubHeader 2");
                sheet.Cells["A3"].PutValue("Data 1");
                sheet.Cells["B3"].PutValue(123);
                sheet.Cells["A4"].PutValue("Data 2");
                sheet.Cells["B4"].PutValue(456);

                // Freeze the first two rows (rows 0 and 1) so that they stay visible while scrolling
                // Parameters: row, column, freezedRows, freezedColumns
                sheet.FreezePanes(2, 0, 2, 0);
                Console.WriteLine("Rows 1-2 have been frozen.");

                // Protect the worksheet to prevent editing of the frozen header area.
                // Provide an empty oldPassword as required by the overload.
                string password = "HeaderProtect123";
                sheet.Protect(ProtectionType.All, password, string.Empty);
                Console.WriteLine($"Worksheet has been protected with password \"{password}\".");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors; do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}