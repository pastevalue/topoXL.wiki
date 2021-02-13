# Installation
The quickest way to get the functionality of *TopoXL* available in Microsoft Excel is to [download](https://github.com/pastevalue/topoXL/raw/master/TopoXL.xlsm) the macro-enabled file which contains all the embedded macros programmed in Visual Basic for Application as well as demo sheets with examples for every function in the library.

Alternatively, for advanced users, files from the [src](https://github.com/pastevalue/topoXL/tree/master/src) folder can be downloaded and imported in an existing macro-enabled *Excel* file. In this scenario you'll need to ensure that for a specific file all dependencies are downloaded. Remember that the available demo file already has a mechanism in place for automatically initializing the centerlines collection via the [```getUserCLs```](https://github.com/pastevalue/topoXL/blob/master/src/XL.bas) method.

NB: The file names prefixed with *Test* are not relevant for any functionality as they store code for unit testing only.

# Usage
In the scenarios where an increased usability of the *TopoXL* functionality is required, the *.xlsm* file can be converted to *.xlam* and referenced in an Excel template file (.*xltx*). By doing so, the functionality will be available straight away in each workbook created based on this template.

Every time a new CL table is added to the *TopoXL* or an old one is edited, the ```refreshCLs``` method needs to be called in order to reflect the changes throughout the workbook.

Also, the functionality can be extended by either creating your own functions on top of the *TopoXL* framework or by referencing other available UDFs. One particular UDF library which we found very useful during the usage of *TopoXL* is related to data manipulation, mainly Arrays and Collections. Its repository can be found [here](https://github.com/cristianbuse/VBA-ArrayTools)

