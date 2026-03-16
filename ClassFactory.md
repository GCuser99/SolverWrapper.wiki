This class is used for object instantiation when referencing SolverWrapper DLL without registration. It is not needed if the ActiveX DLL was registered via the installer. Example usage:
```vba
Dim problem As Object
Set problem = New_SolvProblem
```
| Class  | Method/Property |Description|
| ---------------- | ------------- | ------------- |
|ClassFactory|New_SolvProblem|Instantiates a SolvProblem object|