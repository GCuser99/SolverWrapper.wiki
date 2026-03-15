An arguably more powerful alternative to the callback function for monitoring optimization progress is through the use of SolverWrapper native events, albeit at the cost of a little more work. There are three native events: ```BeforeSolve``` which fires once before optimization begins, ```ShowTrial``` that fires on each trial solution, and ```AfterSolve``` which fires after optimization is completed. Below is an example of how to set up your own event class and connect that to SolverWrapper. 



In order for SolverWrapper events to be triggered, the ```EnableEvents``` property of the ```SolvSolver``` class must be set to ```True```, and a user-created event sink instantiated, as in the following example:



```vba

&#x20;   'enable SolverWrapper native events

&#x20;   oProblem.Solver.EnableEvents = True



&#x20;   If oProblem.Solver.EnableEvents Then

&#x20;       'connect-up user-created events processing class

&#x20;       Dim eventSink As SolverEventSink

&#x20;       Set eventSink = New SolverEventSink

&#x20;       Set eventSink.Problem = oProblem

&#x20;   End If

&#x20;   

&#x20;   oProblem.SolveIt

```

In order then to process the SolverWrapper events, the user should create their own event sink class, such as the example below:

```vba

'Class Name: SolverEventSink (user preference)

'@ModuleDescription "This is an example of a user-written class to process events triggered by the SolvProblem class."

'@folder("SolverWrapper.Examples")



'The EnableEvents property of the SolvSolver class must be set to True to activate SolverWrapper events



Private WithEvents oProblem As SolvProblem



Private Sub oProblem\_ShowTrial(ByVal reason As Long, ByVal trialNum As Long, stopSolver As Boolean)

&#x20;   'this event is triggered for any one of the reasons below

&#x20;   Dim i As Long

&#x20;   

&#x20;   Debug.Print "Trial number: " \& trialNum

&#x20;   Debug.Print "Objective: " \& oProblem.Objective.CellRange.value

&#x20;   

&#x20;   For i = 1 To oProblem.DecisionVars.Count

&#x20;       Debug.Print oProblem.DecisionVars.CellRange(i).Address, oProblem.DecisionVars.CellRange(i).value

&#x20;   Next i

&#x20;   

&#x20;   Debug.Print "Constraints Satisfied? " \& oProblem.Constraints.AreSatisfied

&#x20;   

&#x20;   'decide whether to stop solver based on the reason for the event trigger

&#x20;   Select Case reason

&#x20;       Case SlvCallbackReason.slvShowIterations 'new iteration has completed or user hit esc key

&#x20;           stopSolver = False

&#x20;       Case SlvCallbackReason.slvMaxTimeLimit

&#x20;           stopSolver = True 'if set to True then solver is stopped!

&#x20;       Case SlvCallbackReason.slvMaxIterationsLimit

&#x20;           stopSolver = False

&#x20;       Case SlvCallbackReason.slvMaxSubproblemsLimit

&#x20;           stopSolver = False

&#x20;       Case SlvCallbackReason.slvMaxSolutionsLimit

&#x20;           stopSolver = False

&#x20;   End Select

End Sub



Private Sub oProblem\_BeforeSolve(stopSolver As Boolean)

&#x20;   Debug.Print "Solver started on Worksheet: " \& oProblem.SolverSheet.Name

End Sub



Private Sub oProblem\_AfterSolve(ByVal returnMsgCode As Long, ByVal trialNum As Long)

&#x20;   Debug.Print "Solver completed with iterations= " \& trialNum

&#x20;   Debug.Print "Solver return code= " \& oProblem.Solver.MsgCodeToString(returnMsgCode)

End Sub



Public Property Set Problem(obj As SolvProblem)

&#x20;   Set oProblem = obj

End Property



Private Sub Class\_Terminate()

&#x20;   Set oProblem = Nothing

&#x20;   Debug.Print "terminating SolvEventSink"

End Sub

```



