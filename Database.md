# Introduction

# Syntax Helpers

## Interpolating SQL strings
One of the annoyances of vba, is that its syntax is not well suited for creating SQL queries. The following type of code is all too common:

```vba
strSQL = "SELECT * FROM mytable WHERE foo = " & 5 & " AND bar = '" & "hello" % "'"
```
This is conducive to syntax errors, eyestrain and even combat fatigue. Unfortunately we will not have the secure argument-passing mechanisms that Python provides. But wouldn't it be great, if we could at least write something like:

```python
strSQL = "SELECT * FROM mytable WHERE foo = %s and bar = '%s'" % (5, 'hello')
```
Actually you can! Here is the new form:

```vba
strSQL = Interp("SELECT * FROM mytable WHERE foo = @1 and bar = @2", 5, "hello")
```
> Note how the first argument is the string and the next ones are the values for the interpolation.

It's even better, since you do not have to worry about quoting: the `@2`parameter being a string, the function will automatically quote it.


Database module 
