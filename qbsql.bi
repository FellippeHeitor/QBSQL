'QBSQL - include this file at the top of your program, and qbsql.bm at the end.

'$include:'../INI-Manager/ini.bi'

'Set to -1 to print a status message after every command
DIM SHARED QBSQL_verbose AS _BYTE

'Result of the last selectFrom:
'  QBSQL_Result$(0, c)   = name of column c
'  QBSQL_Result$(r, c)   = value of column c in row r (1 TO QBSQL_ResultRows)
'  QBSQL_ResultId&(r)    = internal ID of row r
DIM SHARED QBSQL_ResultRows AS LONG, QBSQL_ResultColumns AS LONG
REDIM SHARED QBSQL_Result$(0, 0), QBSQL_ResultId&(0)
