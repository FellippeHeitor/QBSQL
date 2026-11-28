'QBSQL - Simple database manager using INI-manager library
'Draws inspiration from SQL, hence the name.
'Fellippe Heitor, 2019

'$include:'qbsql.bi'

QBSQL_verbose = -1

DO
    LINE INPUT c$

    IF parse(c$, "LOAD") THEN
        result = loadDatabase(nextParameter(c$), tableCount$)
        IF NOT result THEN PRINT "Error loading database." ELSE PRINT tableCount$; " tables."
        _CONTINUE
    END IF

    IF parse(c$, "EXIT") THEN
        result = commit
        SYSTEM
    END IF
LOOP

'$include:'qbsql.bm'
