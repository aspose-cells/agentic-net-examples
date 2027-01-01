// Title: Check if an Excel .xlsm workbook’s VBA project is digitally signed using Aspose.Cells for .NET (C#)
// Common Searches: C# code to determine whether a macro-enabled Excel file (.xlsm) has a signed VBA project with Aspose.Cells | how to read the IsSigned and IsValidSigned properties of a VBA project in Aspose.Cells | using Aspose.Cells to verify digital signature of VBA macros in an Excel workbook | Aspose.Cells .NET programmatically detect signed macro workbook | example for checking VBA project signature status in a .xlsm file with C#
// Tags: Aspose.Cells read VBA project signature | C# check VBA IsSigned property | verify signed macro workbook .xlsm | Aspose.Cells VBA digital signature validation | load workbook access VbaProject API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsSignatureCheck
{
    // This example loads an Excel workbook with Aspose.Cells, accesses its VbaProject, reads the IsSigned flag to determine if the VBA project is signed, and if so, reads IsValidSigned to report signature validity. It includes handling for missing files, non‑macro workbooks, and exception reporting.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file path
            string filePath;
            if (args.Length > 0)
            {
                filePath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook (e.g., C:\\Temp\\sample.xlsm): ");
                filePath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrEmpty(filePath))
            {
                Console.WriteLine("No file path provided. Exiting.");
                return;
            }

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(filePath))
                {
                    // The VbaProject property is always available; however, it may be null for non‑macro workbooks.
                    VbaProject vbaProject = workbook.VbaProject;

                    if (vbaProject == null)
                    {
                        Console.WriteLine("The workbook does not contain a VBA project.");
                        return;
                    }

                    // Check if the VBA project is signed
                    bool isSigned = vbaProject.IsSigned;
                    Console.WriteLine($"VBA Project Signed: {isSigned}");

                    // If signed, also report whether the signature is valid
                    if (isSigned)
                    {
                        bool isValid = vbaProject.IsValidSigned;
                        Console.WriteLine($"Signature Valid: {isValid}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
