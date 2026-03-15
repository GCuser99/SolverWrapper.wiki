\### Example Test Code



A set of example test code modules can be found in the \[test folder of the repo](https://github.com/GCuser99/SolverWrapper/tree/main/test). These examples automate solving each of the optimization problems in SOLVSAMP.XLS, which is distributed with MS Office Excel and can be found programmatically in:

```vba

Application.LibraryPath \& "\\..\\SAMPLES\\SOLVSAMP.XLS"

```

...which on many systems resolves to:

```vba

C:\\Program Files\\Microsoft Office\\root\\Office16\\SAMPLES\\SOLVSAMP.XLS

```

Import these test modules into the sample Workbook above, load the \[SolverWrapper VBA source](https://github.com/GCuser99/SolverWrapper/tree/main/src/vba) or set a reference to the \[SolverWrapper DLL](https://github.com/GCuser99/SolverWrapper/tree/main/dist) and then save SOLVSAMP.XLS to SOLVSAMP.XLSM.



These examples should solve each problem without modification.



\[Back to Top](https://github.com/GCuser99/SolverWrapper/wiki#table-of-contents)

\*\*\*





