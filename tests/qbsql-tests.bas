'QBSQL regression tests. Run with tests/run-tests.sh.
$CONSOLE:ONLY

'$include:'../qbsql.bi'

DIM SHARED passed AS LONG, failed AS LONG
CONST DB = "qbsql-test"

QBSQL_verbose = 0
IF _FILEEXISTS(DB + ".ini") THEN KILL DB + ".ini"

PRINT "no database loaded"
ok "createTable", NOT createTable("T", "a text")
ok "insertInto", NOT insertInto("T", "", "1")
ok "update", NOT update("T", "a=1", "")
ok "deleteFrom", NOT deleteFrom("T", "")
ok "truncateTable", NOT truncateTable("T")
ok "dropTable", NOT dropTable("T")
ok "pack", NOT pack
ok "recordCount", recordCount("T") = 0
ok "commit", NOT commit
ok "loadDatabase of missing file", NOT loadDatabase("no-such-db", count$)

PRINT "database"
ok "create database", createDatabase(DB, "")
ok "file created", _FILEEXISTS(DB + ".ini")
ok "IF NOT EXISTS refuses existing database", NOT createDatabase(DB, "IF NOT EXISTS")
same "IF NOT EXISTS keeps the database open", "qbsql-test", ReadSetting("", "database", "name")
QBSQL_Initialize

PRINT "createTable"
ok "spaces after commas accepted", createTable("Customers", "id primary:autoincrement:INT, name text(5),  city text, credit float")
same "column count", "4", ReadSetting("", "table-1", "columns")
same "column summary", "/id/name/city/credit/", ReadSetting("", "table-1", "columnsummary")
same "primary key", "1", ReadSetting("", "table-1", "primarykey")
same "type without constraints", "INT", ReadSetting("", "table-1", "column-1-type")
ok "duplicate table refused", NOT createTable("customers", "a text")
ok "reserved column 'state' refused", NOT createTable("Bad1", "a text,State text")
ok "duplicate column (any case) refused", NOT createTable("Bad2", "name text,Name text")
ok "autoincrement non-int refused", NOT createTable("Bad3", "id autoincrement:text")
ok "two primary keys refused", NOT createTable("Bad4", "a primary:int,b primary:int")
ok "failed creates leave no trace", tableExists("Bad1", idx$) = 0 AND tableExists("Bad4", idx$) = 0
same "failed creates don't use table ids", "1", ReadSetting("", "database", "tableindex")
same "table count", "1", ReadSetting("", "database", "tablecount")

PRINT "insertInto"
ok "two records with spaces", insertInto("Customers", "name, city, credit", "'Annabel', 'Berlin', 3; 'Bob','Paris',7.5")
same "text(5) truncated", "Annab", row$("Customers", 1, "name")
same "autoincrement 1", "1", row$("Customers", 1, "id")
same "autoincrement 2", "2", row$("Customers", 2, "id")
same "space after ; ignored", "Bob", row$("Customers", 2, "name")
ok "all columns when list is empty", insertInto("Customers", "", "'Cid','Rome',10.5")
same "float stored", "10.5", row$("Customers", 3, "credit")
ok "single column, two records", insertInto("Customers", "name", "'X';'Y'")
same "single column record 1", "X", row$("Customers", 4, "name")
same "single column record 2", "Y", row$("Customers", 5, "name")
ok "escaped comma", insertInto("Customers", "name,city", "'Dee','Oslo\, NO'")
same "escaped comma stored", "Oslo, NO", row$("Customers", 6, "city")
ok "too many values refused", NOT insertInto("Customers", "name", "'a','b'")
ok "autoincrement column refused", NOT insertInto("Customers", "id,name", "5,'Eve'")
ok "unknown column refused", NOT insertInto("Customers", "nope", "1")
same "refused inserts write nothing", "6", ReadSetting("", "table-1", "recordindex")
same "record count", "6", LTRIM$(STR$(recordCount("Customers")))

PRINT "update"
ok "SET and WHERE with spaces", update("Customers", "city = 'Frankfurt'", "name = 'Annab'")
same "updated value", "Frankfurt", row$("Customers", 1, "city")
same "other rows untouched", "Paris", row$("Customers", 2, "city")
ok "type conversion", update("Customers", "credit='4.9x'", "name='Bob'")
same "float converted", "4.9", row$("Customers", 2, "credit")
ok "WHERE with escaped comma", update("Customers", "credit=2", "city='Oslo\, NO'")
same "escaped WHERE matched", "2", row$("Customers", 6, "credit")
ok "autoincrement column refused", NOT update("Customers", "id=5", "")
ok "unknown WHERE column refused", NOT update("Customers", "city='x'", "nope=1")
ok "missing operator refused", NOT update("Customers", "city='x'", "name")

PRINT "deleteFrom"
'Annab (3, Frankfurt), Bob (4.9, Paris), X, Y (no credit = 0) and Dee (2, Oslo) match
ok "AND of < and <>", deleteFrom("Customers", "credit<5, city<>'Rome'")
same "record count decreased", "1", LTRIM$(STR$(recordCount("Customers")))
same "survivor", "active", row$("Customers", 3, "state")
ok "<> compares the value, not '>value'", deleteFrom("Customers", "city<>'Rome'")
same "nothing else deleted", "1", LTRIM$(STR$(recordCount("Customers")))

PRINT "pack"
ok "pack", pack
ok "deleted record removed", NOT sectionExists("table-1-1")
ok "survivor kept", sectionExists("table-1-3")
ok "update everything", update("Customers", "credit=99", "")
ok "update doesn't recreate purged records", NOT sectionExists("table-1-1")
same "survivor updated", "99", row$("Customers", 3, "credit")
ok "delete everything", deleteFrom("Customers", "")
ok "delete doesn't recreate purged records", NOT sectionExists("table-1-2")
same "record count zero", "0", LTRIM$(STR$(recordCount("Customers")))

PRINT "tables"
ok "truncate", truncateTable("Customers")
ok "insert after truncate", insertInto("Customers", "name", "'New'")
same "autoincrement restarts", "1", row$("Customers", 7, "id")
ok "drop", dropTable("Customers")
ok "dropped table gone", tableExists("Customers", idx$) = 0
same "table count after drop", "0", ReadSetting("", "database", "tablecount")
ok "recreate dropped table", createTable("Customers", "name text")

PRINT "commit"
autocommitBefore = IniDisableAutoCommit
ok "commit", commit
ok "commit keeps autocommit setting", IniDisableAutoCommit = autocommitBefore
IniClose
ok "reload from disk", loadDatabase(DB, count$)
same "table count on disk", "1", count$

PRINT "overwrite and drop with pending changes"
ok "uncommitted change", createTable("Pending", "a text")
ok "overwrite database", createDatabase(DB, "")
same "overwritten database is empty", "0", ReadSetting("", "database", "tableindex")
ok "uncommitted change", createTable("Pending", "a text")
ok "drop database", dropDatabase(DB, "")
ok "file gone after drop", NOT _FILEEXISTS(DB + ".ini")

PRINT
PRINT passed; "passed,"; failed; "failed"
IF failed THEN SYSTEM 1
SYSTEM

SUB ok (description$, condition)
    IF condition THEN
        passed = passed + 1
        PRINT "  ok: "; description$
    ELSE
        failed = failed + 1
        PRINT "  FAIL: "; description$
    END IF
END SUB

SUB same (description$, expected$, actual$)
    IF expected$ = actual$ THEN
        passed = passed + 1
        PRINT "  ok: "; description$
    ELSE
        failed = failed + 1
        PRINT "  FAIL: "; description$; " (expected '"; expected$; "', got '"; actual$; "')"
    END IF
END SUB

FUNCTION row$ (table$, id AS LONG, column$)
    DIM index$
    IF tableExists(table$, index$) THEN row$ = ReadSetting("", rowSection$("table-" + index$, id), column$)
END FUNCTION

FUNCTION sectionExists%% (section$)
    SHARED IniCODE
    DIM v$
    v$ = ReadSetting("", section$, "state")
    sectionExists%% = (IniCODE <> 14)
END FUNCTION

'$include:'../qbsql.bm'
