## Welcome to Karl's VBScript wiki!

[Is VBScript or VBA Dead/Dying?](https://isvbscriptdead.com/) Nope. It shipped with Windows&reg; 98 through Windows 10. There's no getting rid of it! This project is designed to support folks interested in writing VBScript. 

[Features](#features)  
[Getting Started](#getting-started)  
[Running the Tests](#running-the-tests)  
[Generating the Documentation](#generating-the-documentation)

# Features

- A unit testing framework. This is the only testing framework for VBScript that I know of that is written in VBScript.
- A logger
- A documention generator
- A dependency manager

# Getting Started

After cloning the project, and running the Setup.vbs in the root folder, you can create a script anywhere on your Windows computer and use the provided classes. If you move or rename the `class` folder, you will need to rerun Setup.vbs in order to re-register Includer.wsc.

For example, you can create a .vbs script on the desktop named log.vbs with the following code

    With CreateObject("includer")
        Execute(.read("VBSLogger"))
    End With
    Dim log : Set log = New VBSLogger
    log "this is a log entry"
    log.View 'open the log for viewing
    Set log = Nothing

When you double click the file, a Notepad window should open containing a line like this

    19:24:39 - log.vbs - this is a log entry

showing the time the log entry was made, and the filename of the script that made it.

# Running the Tests

To run the tests, open a console window at the `examples` folder and type `TestLauncher`. 

The TestingFramework class is called from each spec file, and contains the assertion handlers. See the `spec` folder for examples of tests. The VBSTestRunner class is what calls the appropriate test(s) and handles the results and errors. Mocking is not supported yet, and may never be, but it certainly *could* be implemented with VBScript.

# Generating the Documentation

To generate the documentation, based on code comments, go to the examples folder and double click the file Generate-the-docs.vbs. For now, the documentation is in HTML. Markdown would be nice too. Maybe that will be next.