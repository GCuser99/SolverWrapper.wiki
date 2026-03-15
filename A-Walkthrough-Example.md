\### A Walkthrough Example

The following example automates solving the problem in SOLVSAMP.XLS (discussed above) on the "Portfolio of Securities" worksheet. A brief description of the automation code follows.



```vba

Sub Solve\_Portfolio\_of\_Securities()

&#x20;   Dim oProblem As SolvProblem

&#x20;   Dim ws As Worksheet



&#x20;   Set oProblem = New SolvProblem

&#x20;   

&#x20;   Set ws = ThisWorkbook.Worksheets("Portfolio of Securities")

&#x20;   

&#x20;   'Step 1: initialize the problem by passing a reference to the worksheet of interest

&#x20;   oProblem.Initialize ws

&#x20;   

&#x20;   'Step 2: define the objective cell to be optimized

&#x20;   oProblem.Objective.Define "E18", slvMaximize

&#x20;   

&#x20;   'Step 3: add and initialize the decision cell(s)

&#x20;   oProblem.DecisionVars.Add "E10:E14"

&#x20;   oProblem.DecisionVars.Initialize 0.2, 0.2, 0.2, 0.2, 0.2

&#x20;   

&#x20;   'Step 4: set the constraints

&#x20;   With oProblem.Constraints

&#x20;       .AddBounded "E10:E14", 0#, 1#

&#x20;       .Add "E16", slvEqual, 1#

&#x20;       .Add "G18", slvLessThanEqual, 0.071

&#x20;   End With

&#x20;   

&#x20;   'Step 5: set the solver engine to use

&#x20;   oProblem.Solver.Method = slvGRG\_Nonlinear

&#x20;   

&#x20;   'Step 6: set solver options

&#x20;   oProblem.Solver.Options.RandomSeed = 7

&#x20;   

&#x20;   oProblem.Solver.SaveAllTrialSolutions = True



&#x20;   'Step 7: solve the optimization problem

&#x20;   oProblem.SolveIt

&#x20;   

&#x20;   'Step 8: save all trial solutions that passed the constraints to the worksheet for post-processing analysis

&#x20;   If oProblem.Solver.SaveAllTrialSolutions Then

&#x20;       ws.Range("o2:az10000").ClearContents

&#x20;       oProblem.SaveSolutionsToRange ws.Range("o2"), keepOnlyValid:=True

&#x20;   End If

End Sub

```

\*\*Step 1: Initialize.\*\* The first step in setting up a Solver optimization problem is to initialize SolverWrapper by passing a reference of the host Worksheet using the Initialize method of the ```SolvProblem``` class. This is a required step.



\*\*Step 2: Define the Objective.\*\* An important component to an optimization problem is the Objective Function that is to be maximized or minimized by Solver. This is accomplished by defining a single Objective (or Target) cell and Goal Type (Minimize, Maximize, or Target value). This step is required.



\*\*Step 3: Add the Decision Variable(s).\*\* Decision Variables represent variable cells that are used in computing the formulas in the Objective and Constraint cells. Solver adjusts the values in the Decision variable cells to satisfy the limits on constraint cells and to produce the optimized result for the Objective cell. There can be multiple Decision cells defined with the ```Add``` method of the ```SolvDecisionVars``` class, but there must be at least one defined for the problem to be valid. Additionally, the Decision cells can be initialized with reasonable guess values prior to solving with the ```Initialize``` method of the ```SolvDecisionVars``` class. This is a required step.



\*\*Step 4: Set the Constraints.\*\* Constraints are logical conditions that a solution to an optimization problem must satisfy. While setting constraints is not required, it is generally a good practice to apply constraint(s) to each Decision variable in order to narrow the solution space that has to be searched, where possible. Searching an unnecessarily large solution space can be computationally wasteful and expensive. In fact, if using the Evolutionary solver engine, each Decision variable is required to have both low- and high-bound constraints.



Constraints can also be used to limit what type of value a Decision variable can hold, such as an Integer or Binary (0 or 1) type. SolverWrapper exposes the ```SolvConstraints``` class to set and manage constraints. 



\*\*Step 5: Select the Solver Engine.\*\* Solver has three methods for searching the problem solution space. You select which based on the nature of the optimization problem. While the details of each method are beyond the scope of this Wiki, general advice in choosing which to use is as follows:



\* Generalized Reduced Gradient (GRG) Nonlinear: Use for problems that are smooth nonlinear (default).

\* LP Simplex: Use for problems that are linear.

\* Evolutionary: Use for problems that are non-smooth.



\*\*Step 6: Set the Solver Options.\*\* Solver has many optional settings that affect the Solver search, such as convergence criteria, the degree of precision to match constraints, etc. For more info, see the \[SolvOptions class](https://github.com/GCuser99/SolverWrapper/wiki/Object-Model-Overview#solvoptions) in the \[Object Model Overview](https://github.com/GCuser99/SolverWrapper/wiki/Object-Model-Overview).



\*\*Step 7: Solve the Problem.\*\* Finally, after defining the problem by setting the Objective, Decision Variables, and Constraints, and then selecting the Solver Engine and Options the optimization can be solved via the ```SolveIt``` method of the ```SolvProblem``` class. The Excel status bar will show progress and a a final status message.



\*\*Step 8: Post-Processing.\*\* If the user tells SolverWrapper to save all trial solutions, as shown in the above example by setting the ```SaveAllTrialSolutions``` property to True, then those solutions can be saved to an array or a worksheet Range for further analysis.



The image below shows the result of running the above optimization procedure.

<img src="https://github.com/GCuser99/SolverWrapper/blob/main/dev/images/portfolio\_of\_securities.png" alt="EngineeringDesign" width=100% height=100%>



\[Back to Top](https://github.com/GCuser99/SolverWrapper/wiki#table-of-contents)

\*\*\*



