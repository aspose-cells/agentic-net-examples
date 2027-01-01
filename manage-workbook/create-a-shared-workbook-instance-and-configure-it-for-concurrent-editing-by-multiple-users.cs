// Title: Enable shared workbook mode with password and verify protection using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# enable shared workbook for concurrent editing | how to set a password for a shared Excel workbook with Aspose.Cells | C# code to check if a loaded workbook is protected as shared using Aspose.Cells | saving an Excel file as shared mode and reloading it with Aspose.Cells | example of ProtectSharedWorkbook usage in a C# Aspose.Cells project
// Tags: protectsharedworkbook method Aspose.Cells | shared workbook password protection C# | enable concurrent editing Excel Aspose.Cells | verify workbook shared status Aspose.Cells | save workbook as shared xlsx Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace SharedWorkbookDemo
{
    // The sample creates a new Workbook, activates shared workbook mode with ProtectSharedWorkbook and a password, adds sample data, saves it as an XLSX file, then reloads the file and uses Settings.IsProtected to confirm the shared protection, demonstrating concurrent editing setup in C# with Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // 2. Enable shared workbook mode (Aspose.Cells supports this via ProtectSharedWorkbook)
                //    A password is required to protect the shared workbook.
                const string sharedPassword = "SharedPwd123";
                workbook.ProtectSharedWorkbook(sharedPassword);

                // 3. Populate some sample data.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SharedData";

                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(85);

                // 4. Save the workbook to disk.
                string outputPath = "SharedWorkbookDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // 5. Demonstrate loading the workbook and checking shared protection.
                if (File.Exists(outputPath))
                {
                    try
                    {
                        Workbook loaded = new Workbook(outputPath);
                        // The workbook is considered shared if it was protected as a shared workbook.
                        bool isShared = loaded.Settings.IsProtected; // Indicates workbook protection status
                        Console.WriteLine("\nLoaded workbook shared settings:");
                        Console.WriteLine($"  IsShared (protected): {isShared}");
                    }
                    catch (Exception loadEx)
                    {
                        Console.WriteLine("Error loading workbook:");
                        Console.WriteLine(loadEx.Message);
                    }
                }
                else
                {
                    Console.WriteLine($"File '{outputPath}' not found. Skipping load step.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
