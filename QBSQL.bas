'QBSQL - Simple database manager using INI-manager library
'Draws inspiration from SQL, hence the name.
'Fellippe Heitor, 2019
'
'Usage: QBSQL [database]
'Type HELP at the prompt for the list of commands. Input can also be piped
'in from a file; end it with EXIT, or the prompt keeps waiting for more.
$CONSOLE:ONLY

'$include:'qbsql.bi'

ON ERROR GOTO promptError
QBSQL_verbose = -1

PRINT "QBSQL - type HELP for the list of commands, EXIT to quit."
IF LEN(COMMAND$) THEN result = QBSQL_Execute("USE " + COMMAND$)

DO
    PRINT "qbsql> ";
    LINE INPUT c$
    SELECT CASE UCASE$(trimmed$(c$))
        CASE "EXIT", "EXIT;", "QUIT", "QUIT;"
            result = commit
            SYSTEM
    END SELECT
    result = QBSQL_Execute(c$)
nextCommand:
LOOP

promptError:
'report the error instead of stopping the prompt
PRINT "Error"; ERR; "("; _ERRORMESSAGE$; ")"
RESUME nextCommand

'$include:'qbsql.bm'
