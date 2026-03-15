This class is used for object instantiation when referencing SolverWrapper externally from another code project. It is not needed if referencing SolverWrapper from within the same project or when using the [twinBASIC](https://twinbasic.com/) ActiveX DLL solution. Example usage:
```vba
Dim problem As SolverWrapper.SolvProblem
Set problem = SolverWrapper.New_SolvProblem
```
 
| Class  | Method/Property |Description|
| ---------------- | ------------- | ------------- |
|ClassFactory|New_SolvProblem|Instantiates a SolvProblem object|