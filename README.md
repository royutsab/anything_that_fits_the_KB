# anything_that_fits_the_KB
# how to take full web page screenshot
//Using Google Chrome or FirefoxOpen the webpage.Press Ctrl + Shift + I to open Developer Tools.Press Ctrl + Shift + P to open the command menu.
Type screenshot and select Capture full size screenshot.(In Firefox, you can also use the built-in shortcut Ctrl + Shift + S and choose "Save full page")//
//
# To extract or save a specific range of pages from a PDF file that is already stored in Google Drive
// you can do it directly from your web browser without downloading any 
extra software. [1, 2, 3] 
# Method 1: Using the Built-In Google Drive Print Tool
This is the fastest, safest method because it uses Google’s official viewer.

   1. Open the PDF in Google Drive by double-clicking it. [4] 
   2. Click the Print icon in the top-right corner (or press Ctrl + P). This opens the PDF in a new browser tab with a dedicated print interface. [5, 6] 
   3. Click the Print icon again in the top-right corner of this new tab. [7] 
   4. In the print settings window that pops up:
   * Change the Destination to Save as PDF.
      * Change Pages from "All" to Custom.
      * Enter your desired page range (e.g., 2-5 or 1, 3, 7). [8, 9, 10] 
   5. Click Save and choose where to store the new, shorter PDF on your PC. [11] //

# how to covert multiple ppt to pdf in windows
//$pptApp = New-Object -ComObject PowerPoint.Application
$files = Get-ChildItem "C:\file directory\*.ppt*"
foreach ($file in $files) {
    $presentation = $pptApp.Presentations.Open($file.FullName, $false, $false, $false)
    $pdfPath = [System.IO.Path]::ChangeExtension($file.FullName, ".pdf")
    $presentation.SaveAs($pdfPath, 32) # 32 is the code for PDF format
    $presentation.Close()
}
$pptApp.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($pptApp)
//

# best free ai checker
//https://www.turnitindetector.ai/
