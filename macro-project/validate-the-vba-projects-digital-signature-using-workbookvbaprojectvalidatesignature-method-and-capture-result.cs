// Title: Validate an Excel VBA project's digital signature in C# with Aspose.Cells Workbook.VbaProject.ValidateSignature
// Common Searches: how to check if a VBA project in an Excel file is digitally signed using Aspose.Cells C# | using Workbook.VbaProject.ValidateSignature to verify VBA macro signature in .NET | fallback to VbaProject.IsValidSigned when ValidateSignature method is unavailable | save a copy of an Excel workbook after VBA signature validation with Aspose.Cells | load an Excel workbook and access its VBA project in C# Aspose.Cells example
// Tags: Aspose.Cells VBA signature validation C# | Workbook.VbaProject.ValidateSignature method | use VbaProject.IsValidSigned property | load Excel workbook with Aspose.Cells .NET | save workbook after signature verification | invoke ValidateSignature via reflection

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaSignatureValidator
{
    // The example loads an Excel workbook, accesses its VbaProject, confirms the project is signed, then attempts to call Workbook.VbaProject.ValidateSignature via reflection. If the method is missing or fails, it falls back to the VbaProject.IsValidSigned property, outputs whether the signature is valid, and finally saves an unchanged copy of the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve input file path
            // -----------------------------------------------------------------
            string workbookPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.WriteLine("Please provide a valid path to an Excel workbook as the first argument.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Access the VBA project
            // -----------------------------------------------------------------
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project.");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Check whether the VBA project is signed
            // -----------------------------------------------------------------
            if (!vbaProject.IsSigned)
            {
                Console.WriteLine("The VBA project is not signed.");
                return;
            }

            Console.WriteLine("VBA project is signed. Proceeding with signature validation...");

            // -----------------------------------------------------------------
            // 5. Attempt to call the documented ValidateSignature method.
            //    If the method does not exist (e.g., older SDK version),
            //    fall back to the IsValidSigned property.
            // -----------------------------------------------------------------
            bool isSignatureValid = false;
            bool methodInvoked = false;

            try
            {
                // Look for a public instance method named "ValidateSignature"
                MethodInfo validateMethod = vbaProject.GetType()
                    .GetMethod("ValidateSignature", BindingFlags.Public | BindingFlags.Instance, null, Type.EmptyTypes, null);

                if (validateMethod != null)
                {
                    // Assume the method returns a boolean indicating validity
                    object result = validateMethod.Invoke(vbaProject, null);
                    if (result is bool boolResult)
                    {
                        isSignatureValid = boolResult;
                        methodInvoked = true;
                        Console.WriteLine("ValidateSignature method invoked successfully.");
                    }
                    else
                    {
                        Console.WriteLine("ValidateSignature method returned a non-boolean result. Falling back to IsValidSigned.");
                    }
                }
                else
                {
                    Console.WriteLine("ValidateSignature method not found on VbaProject. Falling back to IsValidSigned property.");
                }
            }
            catch (TargetInvocationException tie)
            {
                Console.WriteLine($"ValidateSignature method threw an exception: {tie.InnerException?.Message ?? tie.Message}");
                Console.WriteLine("Falling back to IsValidSigned property.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error while invoking ValidateSignature: {ex.Message}");
                Console.WriteLine("Falling back to IsValidSigned property.");
            }

            // -----------------------------------------------------------------
            // 6. If we couldn't use the method, use the IsValidSigned property.
            // -----------------------------------------------------------------
            if (!methodInvoked)
            {
                isSignatureValid = vbaProject.IsValidSigned;
            }

            // -----------------------------------------------------------------
            // 7. Output the final validation result
            // -----------------------------------------------------------------
            Console.WriteLine($"Signature validation result: {(isSignatureValid ? "VALID" : "INVALID")}");

            // -----------------------------------------------------------------
            // 8. Optional: Save a copy of the workbook (unchanged) to demonstrate that
            //    the operation does not modify the file.
            // -----------------------------------------------------------------
            try
            {
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_validated" + Path.GetExtension(workbookPath));

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" (no changes were made).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook copy: {ex.Message}");
            }
        }
    }
}
