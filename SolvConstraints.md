A class to set/manage Solver constraints. Example usage: 

```vba

Problem.Constraints.Add "B14:G14", slvGreaterThanEqual, 0

```

&#x20;

| Class  | Method/Property |Description|

| ---------------- | ------------- | ------------- |

|SolvConstraints|Add|Adds a constraint to the current problem.|

|SolvConstraints|AddBounded|Adds a bounded constraint to the current problem. Equivalent to adding both cellRef>=lowBound and cellRef<=highBound|

|SolvConstraints|AreSatisfied|Returns True if all model Constraints are satisfied.|

|SolvConstraints|Change|Changes a constraint of the current problem. If cellRef AND relation do not match an existing constraint, then use Relax and Add instead.|

|SolvConstraints|ChangeBounded|Changes a bounded constraint of the current problem.|

|SolvConstraints|Count|Gets the total number of constraints set for the current problem.|

|SolvConstraints|Relax|Deletes a constraint from the current problem.|

|SolvConstraints|RelaxAll|Deletes all constraints from the current problem.|

|SolvConstraints|RelaxBounded|Deletes a bounded constraint from the current problem.|



