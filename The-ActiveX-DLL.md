This repo includes a 32-/64-bit ActiveX DLL compiled in [twinBASIC](https://twinbasic.com/preview.html), as well as a corresponding [Inno Installer](https://github.com/GCuser99/SolverWrapper/tree/main/Installer) for installing the ActiveX DLL on your system. Once installed, the SolverWrapper code library can be referenced by your Excel VBA projects to expose the SolverWrapper object model without having to manage the SolverWrapper source code.

In order to use the ActiveX DLL in your VBA projects, you must set a VBA reference to SolverWrapper. From the VBA IDE, select Tools>References and scroll down the list of references until you see SolverWrapper. Click to set the checkmark and then hit OK from the References dialog.

<img src="https://github.com/GCuser99/SolverWrapper/wiki/img/reference.png" alt="Reference" width=65% height=65%>

Also of note is that the DLL requires no dependencies (such as .Net Framework) and was designed so that it can be used (alternatively) without registration, if use of IntelliSense and the Object Browser are not important.

I have included the [twinBASIC source](https://github.com/GCuser99/SolverWrapper/tree/main/Sources) and [project file](https://github.com/GCuser99/SolverWrapper/tree/main/), and the [Inno Setup script](https://github.com/GCuser99/SolverWrapper/tree/main/Scripts) in case you would like to compile and install from scratch.

For more details on installation, see the [ActiveX DLL FAQ](https://github.com/GCuser99/SolverWrapper/wiki/activex-dll-faq) in this Wiki.

The SolverWrapper's ActiveX DLL Object Model in VBA's Object Browser:
<img src="https://github.com/GCuser99/SolverWrapper/wiki/img/object_browser_view.png" alt="ObjectBrowser" width=65% height=65%>

---

### Next Topic

[Sample Test Code](https://github.com/GCuser99/SolverWrapper/wiki/Sample-Test-Code)



