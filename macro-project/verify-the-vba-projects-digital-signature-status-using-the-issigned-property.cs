// Title: Check if an Excel .xlsm workbook’s VBA project is digitally signed using Aspose.Cells for .NET (IsSigned and IsValidSigned)
// Common Searches: C# code to determine if a VBA project in an .xlsm file is signed with Aspose.Cells | how to use Aspose.Cells VbaProject.IsSigned property in .NET | verify digital signature of Excel macro project using Aspose.Cells for .NET | sample program to read VBA project signature status from workbook with Aspose.Cells | Aspose.Cells check VBA project signature validity in C#
// Tags: Aspose.Cells VbaProject IsSigned | Excel macro digital signature verification .NET | C# load workbook check VBA signature | Aspose.Cells IsValidSigned usage | detect signed VBA project in .xlsm file

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaSignatureChecker
{
    // The example loads an Excel workbook with Aspose.Cells, accesses its VbaProject, and uses the IsSigned property to report whether the VBA project is digitally signed. If the project is signed, it also checks the IsValidSigned property to indicate signature validity, while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath;
            if (args.Length > 0)
            {
                workbookPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook (e.g., C:\\Temp\\sample.xlsm): ");
                workbookPath = Console.ReadLine()?.Trim() ?? string.Empty;
            }

            // Validate the file path
            if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
            {
                Console.Error.WriteLine("Error: The specified file does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is signed
                bool isSigned = vbaProject.IsSigned;
                Console.WriteLine($"VBA Project Signed: {isSigned}");

                // If signed, also check whether the signature is valid
                if (isSigned)
                {
                    bool isValid = vbaProject.IsValidSigned;
                    Console.WriteLine($"VBA Project Signature Valid: {isValid}");
                }
                else
                {
                    Console.WriteLine("Since the VBA project is not signed, signature validity cannot be determined.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
