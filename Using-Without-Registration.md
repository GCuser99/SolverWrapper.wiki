The ActiveX DLL can be called from your VBA projects without registration. You can find the 32- and 64-bit versions of the DLL's in the https://github.com/GCuser99/SolverWrapper/tree/main/Build folder of this repository, or generate your own builds from the .twinproj file.



THIS IS NOT THE RECOMMENDED SETUP, but is shown here just to show the possibilities. If you go the non-registration route, you will not have access to Intelisense nor the Object Browser from VBA.



These are declares needed to run twinBASIC DLL without registration:





```vba

Option Explicit



Public Declare PtrSafe Function New\_SolvProblem Lib "\[Path to DLL]\\SolverWrapper\_win64.dll" () As Object

'Public Declare PtrSafe Function New\_SolvProblem Lib "\[Path to DLL]\\SolverWrapper\_win32.dll" () As Object



Public Enum SlvGoalType

&#x20;   slvMaximize = 1

&#x20;   slvMinimize = 2

&#x20;   slvTargetValue = 3

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 3

End Enum



Public Enum SlvShowTrial

&#x20;   slvContinue = 0

&#x20;   slvStop = 1

&#x20;   \[\_First] = 0

&#x20;   \[\_Last] = 1

End Enum



Public Enum SlvEstimates

&#x20;   slvTangent = 1

&#x20;   slvQuadratic = 2

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 2

End Enum



Public Enum SlvDerivatives

&#x20;   slvForward = 1

&#x20;   slvCentral = 2

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 2

End Enum



Public Enum SlvSearchOption

&#x20;   slvNewton = 1

&#x20;   slvConjugate = 2

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 2

End Enum



Public Enum SlvRelation

&#x20;   slvLessThanEqual = 1

&#x20;   slvEqual = 2

&#x20;   slvGreaterThanEqual = 3

&#x20;   slvInt = 4

&#x20;   slvBin = 5

&#x20;   slvAllDif = 6

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 6

End Enum



Public Enum SlvSolveMethod

&#x20;   slvGRG\_Nonlinear = 1

&#x20;   slvSimplex\_LP = 2

&#x20;   slvEvolutionary = 3

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 3

End Enum



Public Enum SlvCallbackReason

&#x20;   slvShowIterations = 1

&#x20;   slvMaxTimeLimit = 2

&#x20;   slvMaxIterationsLimit = 3

&#x20;   slvMaxSubproblemsLimit = 4

&#x20;   slvMaxSolutionsLimit = 5

&#x20;   \[\_First] = 1

&#x20;   \[\_Last] = 5

End Enum



Private Enum SolverMode

&#x20;   SolveMode = 0

&#x20;   CloseMode = 1

&#x20;   CancelRestoreMode = 2

&#x20;   \[\_First] = 0

&#x20;   \[\_Last] = 2

End Enum



Public Enum SlvMsgCode

&#x20;   slvFoundSolution = 0

&#x20;   slvConvergedOnSolution = 1

&#x20;   slvCannotImproveSolution = 2

&#x20;   slvMaxIterReached = 3

&#x20;   slvObjectiveNotConvergent = 4

&#x20;   slvCouldNotFindSolution = 5

&#x20;   slvStoppedByUser = 6

&#x20;   slvProblemNotLinear = 7

&#x20;   slvProblemTooLarge = 8

&#x20;   slvErrorInObjectiveOrConstraint = 9

&#x20;   slvMaxTimeReached = 10

&#x20;   slvNotEnoughMemory = 11

&#x20;   slvNoDocumentation = 12

&#x20;   slvErrorInModel = 13

&#x20;   slvFoundIntegerSolution = 14

&#x20;   slvMaxSolutionsReached = 15

&#x20;   slvMaxSubProblemsReached = 16

&#x20;   slvConvergedToGlobalSolution = 17

&#x20;   slvAllVariablesMustBeBounded = 18

&#x20;   slvBoundsConflictWithBinOrAllDif = 19

&#x20;   slvBoundsAllowNoSolution = 20

&#x20;   \[\_First] = 0

&#x20;   \[\_Last] = 20

End Enum

```



The example below automates solving the problem in SOLVSAMP.XLS on the "Portfolio of Securities" worksheet.



SOLVSAMP.XLS is distributed with MS Office Excel and can be found in:



```vba

Application.LibraryPath \& "\\..\\SAMPLES\\SOLVSAMP.XLS"

```



which on many systems can be found here:

```vba

C:\\Program Files\\Microsoft Office\\root\\Office16\\SAMPLES\\SOLVSAMP.XLS

```



Copy the code below into the sample workbook and then save SOLVSAMP.XLS to SOLVSAMP.XLSM.





```vba

Option Explicit



'This is a non-linear problem - use slvGRG\_Nonlinear

Sub Solve\_Portfolio\_of\_Securities()

&#x20;   Dim oProblem As Object

&#x20;   Dim ws As Worksheet

&#x20;   

&#x20;   Set oProblem = New\_SolvProblem

&#x20;   

&#x20;   Set ws = ThisWorkbook.Worksheets("Portfolio of Securities")

&#x20;   

&#x20;   'initialize the problem by passing a reference to the worksheet of interest

&#x20;   oProblem.Initialize ws

&#x20;   

&#x20;   'define the objective cell to be optimized

&#x20;   oProblem.Objective.Define "E18", slvMaximize

&#x20;   

&#x20;   'define and initialize the decision cell(s)

&#x20;   oProblem.DecisionVars.Add "E10:E14"

&#x20;   oProblem.DecisionVars.Initialize 0.2, 0.2, 0.2, 0.2, 0.2

&#x20;   

&#x20;   'add some constraints

&#x20;   oProblem.Constraints.AddBounded "E10:E14", 0#, 1#

&#x20;   oProblem.Constraints.Add "E16", slvEqual, 1#

&#x20;   oProblem.Constraints.Add "G18", slvLessThanEqual, 0.071

&#x20;   

&#x20;   'set the solver engine to use

&#x20;   oProblem.Solver.Method = slvGRG\_Nonlinear

&#x20;   

&#x20;   'set some solver options

&#x20;   oProblem.Solver.Options.AssumeNonNeg = True

&#x20;   oProblem.Solver.Options.RandomSeed = 7

&#x20;   

&#x20;   oProblem.Solver.SaveAllTrialSolutions = True



&#x20;   'solve the optimization problem

&#x20;   oProblem.SolveIt

&#x20;   

&#x20;   'save all trial solutions that passed the constraints to the worksheet

&#x20;   If oProblem.Solver.SaveAllTrialSolutions Then

&#x20;       ws.Range("o2:az10000").ClearContents

&#x20;       oProblem.SaveSolutionsToRange ws.Range("o2"), keepOnlyValid:=True

&#x20;   End If

End Sub

```

