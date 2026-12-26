using System;
using System.IO;
using System.Threading;
using Aspose.Cells;
using System.Runtime.InteropServices;

namespace AsposeCellsMhtmlIeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Validate input arguments
            // ------------------------------------------------------------
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: AsposeCellsMhtmlIeDemo <inputWorkbookPath> [outputMhtmlPath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook file not found: {inputPath}");
                return;
            }

            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                // Default output file name in the same folder as the input
                string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_IECompatible.mhtml");
            }

            try
            {
                // ------------------------------------------------------------
                // Load the workbook (multi‑sheet)
                // ------------------------------------------------------------
                Console.WriteLine($"Loading workbook: {inputPath}");
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Configure HTML (MHTML) save options for IE compatibility
                // ------------------------------------------------------------
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.MHtml)
                {
                    // Export all worksheets so that navigation tabs are generated
                    ExportActiveWorksheetOnly = false,

                    // Include hidden worksheets (optional, but keeps the output complete)
                    ExportHiddenWorksheet = true,

                    // Export images as Base64 to avoid external file dependencies in IE
                    ExportImagesAsBase64 = true,

                    // Export grid lines – typical for IE display
                    ExportGridLines = true,

                    // Export row/column headings (new property replaces obsolete ExportHeadings)
                    ExportRowColumnHeadings = true
                };

                // ------------------------------------------------------------
                // Save the workbook as IE‑compatible MHTML
                // ------------------------------------------------------------
                Console.WriteLine($"Saving MHTML to: {outputPath}");
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine("MHTML file saved successfully.");

                // ------------------------------------------------------------
                // Verify tab‑switching functionality in Internet Explorer
                // ------------------------------------------------------------
                VerifyTabsInInternetExplorer(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Launches Internet Explorer, loads the generated MHTML file,
        /// and checks whether the worksheet navigation tabs are present.
        /// </summary>
        /// <param name="mhtmlFilePath">Full path to the MHTML file.</param>
        private static void VerifyTabsInInternetExplorer(string mhtmlFilePath)
        {
            if (string.IsNullOrEmpty(mhtmlFilePath) || !File.Exists(mhtmlFilePath))
            {
                Console.WriteLine("MHTML file not found; cannot launch IE verification.");
                return;
            }

            // Build a file:// URL that IE can navigate to
            string fileUrl = new Uri(Path.GetFullPath(mhtmlFilePath)).AbsoluteUri;
            Console.WriteLine($"Opening Internet Explorer with URL: {fileUrl}");

            dynamic ie = null;
            const int READYSTATE_COMPLETE = 4; // tagREADYSTATE.READYSTATE_COMPLETE

            try
            {
                // Create COM instance of Internet Explorer via ProgID
                Type ieType = Type.GetTypeFromProgID("InternetExplorer.Application");
                if (ieType == null)
                {
                    Console.WriteLine("Internet Explorer COM component not found on this system.");
                    return;
                }

                ie = Activator.CreateInstance(ieType);
                ie.Visible = true;

                // Navigate to the MHTML file
                ie.Navigate(fileUrl);

                // Wait until the page is fully loaded
                while (ie.ReadyState != READYSTATE_COMPLETE)
                {
                    Thread.Sleep(100);
                }

                // Access the DOM of the loaded document
                dynamic document = ie.Document;
                if (document == null)
                {
                    Console.WriteLine("Failed to obtain the document object from IE.");
                    return;
                }

                // Aspose.Cells generates a DIV with id="sheetTabs" that contains the tab navigation.
                dynamic sheetTabs = null;
                try
                {
                    sheetTabs = document.getElementById("sheetTabs");
                }
                catch (Exception getIdEx)
                {
                    Console.WriteLine($"Error while accessing getElementById: {getIdEx.Message}");
                }

                bool tabsFound = sheetTabs != null;
                Console.WriteLine(tabsFound
                    ? "SUCCESS: Worksheet navigation tabs were found in the MHTML document."
                    : "FAILURE: Worksheet navigation tabs were NOT found in the MHTML document.");

                // Optional: simulate a click on the second tab to demonstrate switching (if at least two sheets)
                if (tabsFound)
                {
                    try
                    {
                        // The tabs are rendered as <a> elements inside the sheetTabs DIV.
                        dynamic anchors = sheetTabs.getElementsByTagName("a");
                        if (anchors != null && anchors.length > 1)
                        {
                            Console.WriteLine("Attempting to switch to the second worksheet tab programmatically.");
                            anchors.item(1).click();

                            // Wait a short moment for the content to update
                            Thread.Sleep(500);
                            Console.WriteLine("Tab click simulated. Verify manually that the displayed sheet changed.");
                        }
                        else
                        {
                            Console.WriteLine("Only one worksheet tab detected; cannot demonstrate tab switching.");
                        }
                    }
                    catch (Exception clickEx)
                    {
                        Console.WriteLine($"Error while simulating tab click: {clickEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception during IE automation: {ex.Message}");
            }
            finally
            {
                // Clean up COM object
                if (ie != null)
                {
                    try
                    {
                        ie.Quit();
                    }
                    catch
                    {
                        // ignore cleanup errors
                    }

                    Marshal.ReleaseComObject(ie);
                }
            }
        }
    }
}