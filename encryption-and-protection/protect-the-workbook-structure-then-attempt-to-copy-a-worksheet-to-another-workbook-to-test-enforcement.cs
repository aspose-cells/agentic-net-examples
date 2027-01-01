using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookStructureProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbooks
            string sourcePath = "ProtectedStructure.xlsx";
            string destinationPath = "Destination.xlsx";
            string destinationAfterUnprotectPath = "DestinationAfterUnprotect.xlsx";

            // -------------------------------------------------
            // 1. Create a source workbook and add sample data
            // -------------------------------------------------
            Workbook sourceWorkbook = new Workbook();
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            sourceSheet.Name = "SampleData";
            sourceSheet.Cells["A1"].PutValue("Hello");
            sourceSheet.Cells["B1"].PutValue("World");
            sourceSheet.Cells["A2"].PutValue(DateTime.Now);
            sourceSheet.Cells["B2"].PutValue(12345);

            // -------------------------------------------------
            // 2. Protect the workbook structure with a password
            // -------------------------------------------------
            string workbookPassword = "pwd123";
            sourceWorkbook.Protect(ProtectionType.Structure, workbookPassword);
            Console.WriteLine($"Workbook structure protected with password \"{workbookPassword}\".");

            // Save the protected workbook (optional, just for inspection)
            try
            {
                sourceWorkbook.Save(sourcePath);
                Console.WriteLine($"Protected source workbook saved to \"{sourcePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving protected source workbook: {ex.Message}");
            }

            // -------------------------------------------------
            // 3. Attempt to copy a worksheet from the protected workbook
            // -------------------------------------------------
            Workbook destinationWorkbook = new Workbook(); // starts with a default sheet
            try
            {
                // Copy the source worksheet into the destination workbook.
                // Worksheet.Copy copies the content to the target worksheet.
                sourceWorkbook.Worksheets[0].Copy(destinationWorkbook.Worksheets[0]);
                Console.WriteLine("Worksheet copied successfully (unexpected).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Expected failure when copying from a structure‑protected workbook:");
                Console.WriteLine($"  Exception: {ex.Message}");
            }

            // Save the destination workbook after the failed attempt
            try
            {
                destinationWorkbook.Save(destinationPath);
                Console.WriteLine($"Destination workbook (after failed copy) saved to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving destination workbook: {ex.Message}");
            }

            // -------------------------------------------------
            // 4. Unprotect the source workbook and try copying again
            // -------------------------------------------------
            try
            {
                sourceWorkbook.Unprotect(workbookPassword);
                Console.WriteLine("Source workbook successfully unprotected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error during unprotecting the source workbook:");
                Console.WriteLine($"  Exception: {ex.Message}");
                return; // Cannot proceed without unprotecting
            }

            // Attempt the copy again – this time it should succeed
            try
            {
                sourceWorkbook.Worksheets[0].Copy(destinationWorkbook.Worksheets[0]);
                Console.WriteLine("Worksheet copied successfully after unprotecting the source workbook.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected failure when copying after unprotect:");
                Console.WriteLine($"  Exception: {ex.Message}");
            }

            // Save the final destination workbook
            try
            {
                destinationWorkbook.Save(destinationAfterUnprotectPath);
                Console.WriteLine($"Final destination workbook saved to \"{destinationAfterUnprotectPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving final destination workbook: {ex.Message}");
            }

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}