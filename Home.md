## Welcome to Karl's VBScript wiki!

[Is VBScript dead or dying?](https://isvbscriptdead.com/) Nope. It shipped with Windows&reg; 98 through Windows 10. There's no getting rid of it! This project is designed to support folks interested in writing VBScript. 

[Features](#features)  
[Requirements](#requirements)  
[Getting Started](#getting-started)  
[Generating the Documentation](#generating-the-documentation)  
[Running the Tests](#running-the-tests)  
[Writing a test](#writing-a-test)  
[Running a test](#running-a-test)

# Features

- A [testing framework](../blob/master/class/TestingFramework.vbs) 
  and [test runner](../blob/master/class/VBSTestRunner.vbs)
- A [logger](../blob/master/class/VBSLogger.vbs)
- A [documentation generator](../blob/master/class/DocGenerator.vbs)
- A [dependency manager](../blob/master/docs/VBScriptClasses.md#includer)
- An [example of compiling C# files](../blob/master/.Net) using the .NET framework compiler for availability to COM, e.g. VBScript.
- A [troubleshooter](../blob/master/examples/Fixer.md) for problems related to `.vbs`, `.wsf`, and `.hta` scripts not working.

# Requirements

Some version of Windows&reg; is required, from Windows 98 through Windows 10.

# Getting Started

After cloning the project, and running `Setup.bat` in the project folder, you can create a script anywhere on your computer and use the provided classes. For example, if you create a `.vbs` script on the desktop named `log.vbs` with the following code,

```vb
'log.vbs
With CreateObject("VBScripting.Includer")
    Execute .read("VBSLogger")
End With
Dim log : Set log = New VBSLogger

log "this is a log entry"
log.View 'open the log for viewing
Set log = Nothing
```

when you double click the script, `log.vbs`, a Notepad window should open containing a line like this

    19:24:39 - log.vbs - this is a log entry

showing the time the log entry was made, and the filename of the script that made it.  

If you move or rename the `class` folder, you will need to modify and rerun `Setup.vbs` in order to re-register the dependency manager, `Includer.wsc`.

# Generating the Documentation

To generate or regenerate the VBScript documentation based on code comments, go to the `examples` folder and double click the file `Generate-the-VBScript-docs.vbs`. To generate the C# docs from code comments, double click `Generate-the-CSharp-docs.vbs`. Note: To regenerate the C# docs after making changes to code comments, the .cs file must be recompiled before running the .vbs script, in order to regenerate the .xml file.

In the list of the available classes and functions, click an item to expand it.

![Cropped image of the documentation, with a list item expanded](https://github.com/koswald/vbscript/blob/master/docs/img/doc.png)

# Running the Tests

To run the tests, open a console window at the `examples\test launchers` folder and type `TestLauncher`. This will run all of the standard tests in the `spec` folder.

The TestingFramework class is called from each spec file, and contains the assertion handlers. The VBSTestRunner class is what calls the appropriate test(s) and handles the results and errors. Mocking is not supported yet, and may never be, but it certainly *could* be implemented with VBScript.

# Writing a test

Here is a snippet of a unit test from [VBSValidator.spec.vbs](../blob/master/spec/VBSValidator.spec.vbs)

```vb
With CreateObject("includer")
    Execute(.read("VBSValidator"))
    Execute(.read("TestingFramework"))
End With

Dim val : Set val = New VBSValidator 'Class Under Test

With New TestingFramework
    .describe "VBSValidator class"

    .it "should return True when IsBoolean is given a True"

        .AssertEqual val.IsBoolean(True), True

    ' ' '
End With
```

# Running a Test

Here is an example of a [test launcher](../blob/master/examples/test%20launchers/TestLauncherStandard.vbs)

```vb
Main
Sub Main
    With CreateObject("includer")
        Execute(.read("VBSTestRunner"))
    End With
    Dim testRunner : Set testRunner = New VBSTestRunner
    With WScript.Arguments
        If .Count Then

            'if it is desired to run just a single test file, pass it in on the 
            'command line, using a relative path, relative to the spec folder

            testRunner.SetSpecFile .item(0)
        End If
    End With

    'specify the folder containing the tests; path is relative to this script

    testRunner.SetSpecFolder "../spec"

    'run the tests

    testRunner.Run
End Sub
```

By default, the TestRunner looks for files named `*.spec.vbs` (regex `.*\.spec\.vbs`), but this can be changed using the `SetSpecPattern` method. The command line parameter for specifying a single test takes a relative path, not a regular expression.