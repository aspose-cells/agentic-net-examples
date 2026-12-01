// Title: How to add try‑catch error handling and detailed logging for workbook signing with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells sign workbook with certificate and catch signing exceptions | log detailed error information when using Workbook.Sign method in Aspose.Cells | handle inner TargetInvocationException during Excel signing with Aspose.Cells | wrap Aspose.Cells workbook signing in try catch and output stack trace | detect missing certificate file before signing Excel using Aspose.Cells C#
// Tags: Aspose.Cells workbook signing exception handling | C# try-catch for Aspose.Cells Sign method | logging Aspose.Cells signing errors | reflection invocation of Workbook.Sign in C# | saving signed Excel workbook with Aspose.Cells

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example loads an Excel workbook, uses reflection to call Workbook.Sign with a PFX certificate, encloses the signing call in nested try‑catch blocks to capture and log both direct and inner exceptions, validates required files, and saves the signed workbook while providing detailed error output for any failures.
class Program
{
    static void Main()
    {
        // Paths to the files used in the example.
        // Ensure these files exist in the same directory as the executable
        // or provide absolute paths.
        string inputWorkbookPath = "input.xlsx";
        string signedWorkbookPath = "signed_output.xlsx";
        string certificatePath = "certificate.pfx";
        string certificatePassword = "password";

        // Basic validation of required files.
        if (!File.Exists(inputWorkbookPath))
        {
            Console.Error.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
            return;
        }

        if (!File.Exists(certificatePath))
        {
            Console.Error.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
            return;
        }

        try
        {
            // Load the workbook that will be signed.
            Workbook workbook = new Workbook(inputWorkbookPath);

            // Attempt to sign the workbook using reflection (compatible with different Aspose.Cells versions).
            MethodInfo signMethod = typeof(Workbook).GetMethod(
                "Sign",
                new[] { typeof(string), typeof(string), typeof(string), typeof(string) });

            if (signMethod != null)
            {
                try
                {
                    // Invoke the Sign method if it exists.
                    signMethod.Invoke(
                        workbook,
                        new object[] { certificatePath, certificatePassword, "Signed by Aspose.Cells example", "MyCompany" });
                }
                catch (TargetInvocationException tie) when (tie.InnerException != null)
                {
                    Console.Error.WriteLine("An error occurred during the signing process (inner exception):");
                    Console.Error.WriteLine($"Message   : {tie.InnerException.Message}");
                    Console.Error.WriteLine($"StackTrace: {tie.InnerException.StackTrace}");
                    // Rethrow to be caught by the outer catch block if needed.
                    throw tie.InnerException;
                }
                catch (Exception signEx)
                {
                    Console.Error.WriteLine("An error occurred during the signing process:");
                    Console.Error.WriteLine($"Message   : {signEx.Message}");
                    Console.Error.WriteLine($"StackTrace: {signEx.StackTrace}");
                    // Rethrow to be caught by the outer catch block if needed.
                    throw;
                }
            }
            else
            {
                Console.WriteLine("Signing API not available in this version of Aspose.Cells. Skipping signing step.");
            }

            // Save the (signed) workbook.
            workbook.Save(signedWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook processed successfully and saved to '{signedWorkbookPath}'.");
        }
        catch (Exception ex)
        {
            // Log detailed error information.
            Console.Error.WriteLine("An exception occurred while processing the workbook:");
            Console.Error.WriteLine($"Message   : {ex.Message}");
            Console.Error.WriteLine($"Source    : {ex.Source}");
            Console.Error.WriteLine($"StackTrace: {ex.StackTrace}");

            if (ex.InnerException != null)
            {
                Console.Error.WriteLine("Inner Exception details:");
                Console.Error.WriteLine($"Message   : {ex.InnerException.Message}");
                Console.Error.WriteLine($"StackTrace: {ex.InnerException.StackTrace}");
            }
        }
    }
}
