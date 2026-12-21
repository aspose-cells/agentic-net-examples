// Title: How to protect the structure of an XLS workbook with a complex Unicode password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# protect workbook structure with special characters in password | prevent sheet reordering in XLS files using Aspose.Cells .NET API | set complex password including Unicode for Excel workbook protection in C# | save protected XLS workbook with XlsSaveOptions in Aspose.Cells | verify workbook structure protection by attempting wrong password in Aspose.Cells
// Tags: Aspose.Cells workbook structure lock | complex password Excel protection .NET | Unicode password Aspose.Cells | XLS sheet reordering prevention | Aspose.Cells XlsSaveOptions usage

using System;
using System.IO;
using Aspose.Cells;

namespace ProtectWorkbookStructure
{
    // The example creates a sample XLS workbook if missing, loads it, applies workbook‑structure protection with a complex password containing Unicode characters, saves the protected file using XlsSaveOptions, and then verifies the protection by trying to unprotect with an incorrect password followed by the correct one.
    class Program
    {
        // Complex password – includes upper/lower case, numbers, symbols and Unicode characters
        private const string ComplexPassword = "P@55w0rd!#2023$%^&*()_+漢字";

        // Input and output file names (placed in the same folder as the executable)
        private const string InputFileName = "input.xls";
        private const string OutputFileName = "protected.xls";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the input file exists; if not, create a sample workbook.
                if (!File.Exists(InputFileName))
                {
                    CreateSampleWorkbook(InputFileName);
                    Console.WriteLine($"Sample workbook created: {InputFileName}");
                }

                // Load the workbook from the existing XLS file.
                Workbook workbook = new Workbook(InputFileName);
                Console.WriteLine($"Workbook loaded. Sheet count: {workbook.Worksheets.Count}");

                // Protect the workbook structure with a complex password.
                // Workbook.Protect overload accepts (ProtectionType, string password).
                workbook.Protect(ProtectionType.Structure, ComplexPassword);
                Console.WriteLine("Workbook structure protected with a complex password.");

                // Save the protected workbook as an XLS file.
                XlsSaveOptions saveOptions = new XlsSaveOptions();
                workbook.Save(OutputFileName, saveOptions);
                Console.WriteLine($"Protected workbook saved as: {OutputFileName}");

                // Verify protection by attempting to unprotect with a wrong password (expected to fail).
                VerifyProtection(OutputFileName);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();

                // Worksheet 1
                Worksheet ws1 = wb.Worksheets[0];
                ws1.Name = "Summary";
                ws1.Cells["A1"].PutValue("Report Summary");
                ws1.Cells["A2"].PutValue(DateTime.Now);

                // Worksheet 2
                Worksheet ws2 = wb.Worksheets.Add("Data");
                ws2.Cells["A1"].PutValue("ID");
                ws2.Cells["B1"].PutValue("Value");
                for (int i = 2; i <= 6; i++)
                {
                    ws2.Cells[$"A{i}"].PutValue(i - 1);
                    ws2.Cells[$"B{i}"].PutValue((i - 1) * 10);
                }

                // Worksheet 3
                Worksheet ws3 = wb.Worksheets.Add("Notes");
                ws3.Cells["A1"].PutValue("Notes");
                ws3.Cells["A2"].PutValue("This workbook will be protected.");

                // Save as XLS using XlsSaveOptions
                XlsSaveOptions options = new XlsSaveOptions();
                wb.Save(path, options);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }

        private static void VerifyProtection(string protectedPath)
        {
            try
            {
                Workbook protectedWb = new Workbook(protectedPath);
                // Attempt to unprotect with a wrong password – should throw an exception.
                protectedWb.Unprotect("WrongPassword");
                Console.WriteLine("Unexpectedly unprotected the workbook with a wrong password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Verification: Unable to unprotect with wrong password (as expected).");
                Console.WriteLine($"Exception message: {ex.Message}");
            }

            try
            {
                Workbook protectedWb = new Workbook(protectedPath);
                // Unprotect with the correct password.
                protectedWb.Unprotect(ComplexPassword);
                Console.WriteLine("Verification: Workbook successfully unprotected with the correct password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Verification failed: Could not unprotect with the correct password.");
                Console.WriteLine($"Exception message: {ex.Message}");
            }
        }
    }
}
