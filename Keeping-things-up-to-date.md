## FormModerniserDevUtility Module

This module is designed to make it easier to integrate files from this project into another project - and keep things up-to-date - no matter whether Form Moderniser files are being modified from within another project or directly within its own project.

### Importing Files
The VFMImport procedure imports all FormModerniser-specific modules - checking for the version of the files already within a project against the version associated with the files being imported.

#### Files that this won't import:
- It doesn't import the FormModerniserDevUtility module itself - if the version of this module differs from the version in the import set, a warning will be shown - and you will need to import the new version manually before being able to continue.
- Word/Excel/PowerPoint specific files - i.e. FormModerniserDev[PPT|Excel|Word] - which also have to be imported manually: you need to have already imported the relevant one of these modules for all of this to work.

#### Module names
Note that you may end up with renamed modules after running this - e.g. FormModerniserModule1 - you should remove the "1" from the end of the names of any of these.

### Exporting Files
Run VFMExport to export all relevant FormModerniser files. This exports all of the FormModerniser files except for MainModule and any forms.

### Trusting access to VBA project object model
You will need to set this: File -> Options -> Trust Center -> Trust Center Settings...