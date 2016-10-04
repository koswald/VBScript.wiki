## Welcome to Karl's VBScript wiki!

[Is VBScript or VBA Dead/Dying?](https://isvbscriptdead.com/) No! This project is designed for folks interested in writing VBScript (for Windows computers). 

[Features](#features)  
[Getting Started](#getting-started)  
[Running the Tests](#running-the-tests)  
[Generating the Documentation](#generating-the-documentation)

# Features

- A unit testing framework. This could be the only testing framework for VBScript written in VBScript. I know of no other.
- A logger
- A documention generator
- A dependency manager

# Getting Started

After cloning the project, and running the Setup.vbs in the root folder, you can create a script anywhere on your Windows computer and use the provided classes in their current location. If you move the folder, you will need to rerun Setup.vbs to register

For example, you can create a .vbs script on the desktop named log.vbs with the following code

    With CreateObject("includer")
        Execute(.read("VBSLogger"))
    End With
    Dim log : Set log = New VBSLogger
    log "this is a log entry"
    log.View
    Set log = Nothing

When you double click the file, a Notepad window should open containing a line like this

     19:24:39 - log.vbs - this is a log entry

showing the time the log entry was made, and the filename of the script that made it.

# Running the Tests

To run the tests, open a console window at the `examples` folder and type `TestLauncher`.

# Generating the Documentation

To generate the documentation, go to the examples folder and double click the file Generate-the-docs.vbs.