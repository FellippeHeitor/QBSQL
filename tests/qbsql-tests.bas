'QBSQL regression tests. Run with tests/run-tests.sh.
$CONSOLE:ONLY

'$include:'../qbsql.bi'

DIM SHARED passed AS LONG, failed AS LONG
CONST DB = "qbsql-test"

ON ERROR GOTO testError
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
ok "selectFrom", NOT selectFrom("T", "", "")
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

PRINT "selectFrom"
ok "select *", selectFrom("Customers", "*", "")
same "all rows", "6", num$(QBSQL_ResultRows)
same "all columns", "4", num$(QBSQL_ResultColumns)
same "header", "id,name,city,credit", resultRow$(0)
same "first row", "1,Annab,Frankfurt,3", resultRow$(1)
same "row without some values", "4,X,,", resultRow$(4)
same "row id", "6", num$(QBSQL_ResultId&(6))
ok "empty column list = all columns", selectFrom("Customers", "", "")
same "empty list columns", "4", num$(QBSQL_ResultColumns)
ok "chosen columns, in chosen order", selectFrom("Customers", "credit, name", "credit>4")
same "chosen header", "credit,name", resultRow$(0)
same "matching rows", "2", num$(QBSQL_ResultRows)
same "matching row 1", "4.9,Bob", resultRow$(1)
same "matching row 2", "10.5,Cid", resultRow$(2)
ok "no matches is not an error", selectFrom("Customers", "name", "city='Nowhere'")
same "no rows", "0", num$(QBSQL_ResultRows)
same "header without rows", "name", resultRow$(0)
ok "unknown column refused", NOT selectFrom("Customers", "name,nope", "")
same "failed select clears result", "0", num$(QBSQL_ResultColumns)
ok "unknown table refused", NOT selectFrom("Nope", "", "")
ok "bad WHERE refused", NOT selectFrom("Customers", "", "nope=1")

PRINT "WHERE operators"
'Annab (Frankfurt, 3), Bob (Paris, 4.9), Cid (Rome, 10.5), X and Y (no city or credit), Dee (Oslo, NO, 2)
ok ">=", selectFrom("Customers", "name", "credit>=4.9")
same ">= rows", "Bob|Cid", resultRows$
ok "<=", selectFrom("Customers", "name", "credit <= 3")
same "<= rows", "Annab|X|Y|Dee", resultRows$
ok "= on float compares numbers", selectFrom("Customers", "name", "credit=4.90")
same "4.90 matches 4.9", "Bob", resultRows$
ok "<> on float compares numbers", selectFrom("Customers", "name", "credit<>4.90")
same "<> rows", "Annab|Cid|X|Y|Dee", resultRows$
ok "!=", selectFrom("Customers", "name", "credit != 4.9")
same "!= rows", "Annab|Cid|X|Y|Dee", resultRows$
ok "= on int compares numbers", selectFrom("Customers", "name", "id='2.0'")
same "2.0 matches 2", "Bob", resultRows$
ok ">= on int", selectFrom("Customers", "name", "id>=5")
same ">= int rows", "Y|Dee", resultRows$
ok "> on text compares text", selectFrom("Customers", "name", "city>'Paris'")
same "> text rows", "Cid", resultRows$
ok "< on text compares text", selectFrom("Customers", "name", "city<'P'")
same "< text rows", "Annab|X|Y|Dee", resultRows$
ok "<= on text, escaped comma", selectFrom("Customers", "name", "city<='Oslo\, NO', city>''")
same "<= text rows", "Annab|Dee", resultRows$
ok "LIKE prefix, any case", selectFrom("Customers", "name", "name LIKE 'b%'")
same "LIKE prefix rows", "Bob", resultRows$
ok "LIKE _", selectFrom("Customers", "name", "name like '_'")
same "LIKE _ rows", "X|Y", resultRows$
ok "LIKE inside", selectFrom("Customers", "name", "city LIKE '%o%'")
same "LIKE inside rows", "Cid|Dee", resultRows$
ok "LIKE backtracking", selectFrom("Customers", "name", "name LIKE 'A%a%b'")
same "LIKE backtracking rows", "Annab", resultRows$
ok "LIKE no match", selectFrom("Customers", "name", "name LIKE 'A%n%x'")
same "LIKE no match rows", "0", num$(QBSQL_ResultRows)
ok "LIKE empty pattern", selectFrom("Customers", "name", "city LIKE ''")
same "LIKE empty rows", "X|Y", resultRows$
ok "LIKE with operator characters in pattern", selectFrom("Customers", "name", "name LIKE '%<=%'")
same "no rows contain <=", "0", num$(QBSQL_ResultRows)
ok "NOT LIKE", selectFrom("Customers", "name", "name NOT LIKE '%b'")
same "NOT LIKE rows", "Cid|X|Y|Dee", resultRows$
ok "LIKE on a number column", selectFrom("Customers", "name", "credit LIKE '%.%'")
same "LIKE number rows", "Bob|Cid", resultRows$
ok "LIKE AND >=", selectFrom("Customers", "name", "city LIKE '%o%', credit >= 5")
same "LIKE AND >= rows", "Cid", resultRows$
ok "word 'like' as a value", selectFrom("Customers", "name", "name = 'like'")
same "word 'like' rows", "0", num$(QBSQL_ResultRows)
ok "LIKE without column refused", NOT selectFrom("Customers", "name", "LIKE 'a'")
ok "LIKE on unknown column refused", NOT selectFrom("Customers", "name", "nope LIKE 'a'")

PRINT "AND, OR, NOT, brackets"
ok "OR", selectFrom("Customers", "name", "credit > 10 OR name = 'Bob'")
same "OR rows", "Bob|Cid", resultRows$
ok "or in lower case", selectFrom("Customers", "name", "name='Bob' or credit>10")
same "or rows", "Bob|Cid", resultRows$
ok "comma binds tighter than OR", selectFrom("Customers", "name", "name='X' OR name='Y', credit>=0")
same "comma precedence rows", "X|Y", resultRows$
ok "AND binds tighter than OR", selectFrom("Customers", "name", "name='Annab' OR name='Bob' AND credit > 4")
same "AND precedence rows", "Annab|Bob", resultRows$
ok "brackets", selectFrom("Customers", "name", "(name='Annab' OR name='Bob') AND credit > 4")
same "bracket rows", "Bob", resultRows$
ok "nested brackets", selectFrom("Customers", "name", "((credit>=10))")
same "nested bracket rows", "Cid", resultRows$
ok "NOT", selectFrom("Customers", "name", "NOT city LIKE '%o%'")
same "NOT rows", "Annab|Bob|X|Y", resultRows$
ok "NOT with brackets", selectFrom("Customers", "name", "NOT (credit > 3 OR city = '')")
same "NOT bracket rows", "Annab|Dee", resultRows$
ok "NOT LIKE and NOT", selectFrom("Customers", "name", "name NOT LIKE '%b' AND NOT name = 'X'")
same "NOT LIKE and NOT rows", "Cid|Y|Dee", resultRows$
ok "OR with escaped comma", selectFrom("Customers", "name", "city='Oslo\, NO' OR city='Rome'")
same "escaped comma OR rows", "Cid|Dee", resultRows$
ok "OR and brackets inside quotes", selectFrom("Customers", "name", "city = 'a OR (b'")
same "quoted OR rows", "0", num$(QBSQL_ResultRows)
ok "column names containing or/and/not", createTable("Words", "orders int, android text, notes text")
ok "insert words", insertInto("Words", "", "1, 'x', 'n'; 2, 'y', 'm'")
ok "words are not operators", selectFrom("Words", "android", "orders=2 or notes='n'")
same "word rows", "x|y", resultRows$
ok "drop words table", dropTable("Words")
ok "dangling OR refused", NOT selectFrom("Customers", "name", "name='Bob' OR")
ok "leading OR refused", NOT selectFrom("Customers", "name", "OR name='Bob'")
ok "unclosed bracket refused", NOT selectFrom("Customers", "name", "(name='Bob'")
ok "extra bracket refused", NOT selectFrom("Customers", "name", "name='Bob')")
ok "empty brackets refused", NOT selectFrom("Customers", "name", "()")
ok "double AND refused", NOT selectFrom("Customers", "name", "name='Bob' AND AND credit>1")
ok "NOT alone refused", NOT selectFrom("Customers", "name", "NOT")
ok "bad condition inside OR refused", NOT selectFrom("Customers", "name", "name='Bob' OR nope=1")

PRINT "ORDER BY, LIMIT, COUNT(*)"
ok "order by number DESC", selectRows("Customers", "name", "", "credit DESC", 0, -1)
same "numeric order, stable for ties", "Cid|Bob|Annab|Dee|X|Y", resultRows$
same "row ids follow the order", "3", num$(QBSQL_ResultId&(1))
ok "order by number ASC", selectRows("Customers", "name", "", "credit asc", 0, -1)
same "10.5 sorts after 4.9", "X|Y|Dee|Annab|Bob|Cid", resultRows$
ok "order by text", selectRows("Customers", "name", "", "city", 0, -1)
same "text order", "X|Y|Annab|Dee|Bob|Cid", resultRows$
ok "order by two columns", selectRows("Customers", "name", "", "city DESC, name DESC", 0, -1)
same "second key breaks ties", "Cid|Bob|Dee|Annab|Y|X", resultRows$
ok "order with WHERE", selectRows("Customers", "name, credit", "credit>0", "name DESC", 0, -1)
same "ordered matches", "Dee,2|Cid,10.5|Bob,4.9|Annab,3", resultRows$
ok "limit", selectRows("Customers", "name", "", "credit DESC", 0, 2)
same "limit rows", "Cid|Bob", resultRows$
ok "offset and limit", selectRows("Customers", "name", "", "credit DESC", 1, 2)
same "offset rows", "Bob|Annab", resultRows$
ok "offset near the end", selectRows("Customers", "name", "", "credit DESC", 5, 10)
same "last row", "Y", resultRows$
ok "offset past the end", selectRows("Customers", "name", "", "", 10, -1)
same "no rows past the end", "0/name", num$(QBSQL_ResultRows) + "/" + resultRow$(0)
ok "limit 0", selectRows("Customers", "name", "", "", 0, 0)
same "limit 0 rows", "0", num$(QBSQL_ResultRows)
ok "unknown ORDER BY column refused", NOT selectRows("Customers", "name", "", "nope DESC", 0, -1)
ok "count(*)", selectRows("Customers", "count(*)", "credit>=3", "", 0, -1)
same "count result", "COUNT(*)/3", resultRow$(0) + "/" + resultRow$(1)
ok "count with spaces, through selectFrom", selectFrom("Customers", "COUNT( * )", "")
same "count all", "6", resultRows$
ok "count of nothing", selectFrom("Customers", "count(*)", "name='Nobody'")
same "count zero", "1/0", num$(QBSQL_ResultRows) + "/" + resultRows$
ok "count(*) with other columns refused", NOT selectFrom("Customers", "count(*), name", "")
ok "selectFrom keeps insertion order", selectFrom("Customers", "name", "")
same "insertion order", "Annab|Bob|Cid|X|Y|Dee", resultRows$
same "plural", "0 records/1 record/2 records", plural$(0, "record") + "/" + plural$(1, "record") + "/" + plural$(2, "record")

PRINT "deleteFrom"
'Annab (3, Frankfurt), Bob (4.9, Paris), X, Y (no credit = 0) and Dee (2, Oslo) match
ok "AND of < and <>", deleteFrom("Customers", "credit<5, city<>'Rome'")
same "record count decreased", "1", LTRIM$(STR$(recordCount("Customers")))
same "survivor", "active", row$("Customers", 3, "state")
ok "select skips deleted rows", selectFrom("Customers", "name", "")
same "only survivor selected", "Cid/1", resultRow$(1) + "/" + num$(QBSQL_ResultRows)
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
ok "select after pack", selectFrom("Customers", "", "")
same "select returns no purged rows", "0", num$(QBSQL_ResultRows)

PRINT "tables"
ok "truncate", truncateTable("Customers")
ok "insert after truncate", insertInto("Customers", "name", "'New'")
same "autoincrement restarts", "1", row$("Customers", 7, "id")
ok "drop", dropTable("Customers")
ok "dropped table gone", tableExists("Customers", idx$) = 0
same "table count after drop", "0", ReadSetting("", "database", "tablecount")
ok "recreate dropped table", createTable("Customers", "name text")

PRINT "primary key"
ok "text key table", createTable("Codes", "code primary:text(3), n int")
ok "unique keys", insertInto("Codes", "code, n", "'abc', 1; 'abd', 2")
ok "existing key refused", NOT insertInto("Codes", "code, n", "'abc', 3")
ok "key repeated in one batch refused", NOT insertInto("Codes", "", "'xyz', 1; 'xyz', 2")
same "refused inserts write nothing", "2/2", num$(recordCount("Codes")) + "/" + ReadSetting("", "table-" + tableId$("Codes"), "recordindex")
ok "key compared after truncation to text(3)", NOT insertInto("Codes", "", "'abcdef', 5")
ok "keys are case-sensitive", insertInto("Codes", "", "'ABC', 4")
ok "key missing from column list refused", NOT insertInto("Codes", "n", "7")
ok "record without the key value refused", NOT insertInto("Codes", "n, code", "7")
ok "empty key refused", NOT insertInto("Codes", "", "'', 7")
ok "deleted row frees its key", deleteFrom("Codes", "code='abd'")
ok "freed key reused", insertInto("Codes", "", "'abd', 8")
ok "update to a taken key refused", NOT update("Codes", "code='abc'", "code='abd'")
same "refused update writes nothing", "abd", row$("Codes", 4, "code")
ok "update to its own key", update("Codes", "code='abd', n=9", "code='abd'")
same "own-key update applied", "9", row$("Codes", 4, "n")
ok "update to a new key", update("Codes", "code='new'", "n=9")
same "new key stored", "new", row$("Codes", 4, "code")
ok "one key for many rows refused", NOT update("Codes", "code='zzz'", "n>0")
ok "key update matching nothing", update("Codes", "code='zzz'", "code='nope'")
ok "empty key in update refused", NOT update("Codes", "code=''", "code='new'")
ok "non-key update on many rows", update("Codes", "n=0", "")
ok "update with OR", update("Codes", "n=5", "code='abc' OR code='ABC'")
ok "OR update applied", selectFrom("Codes", "code", "n=5")
same "OR updated rows", "abc|ABC", resultRows$
ok "delete with NOT", deleteFrom("Codes", "NOT n=5")
same "NOT deleted rows", "2", num$(recordCount("Codes"))
ok "int key table", createTable("Nums", "k primary:int, v text")
ok "int keys", insertInto("Nums", "", "1, 'a'; 2.7, 'b'")
same "int key converted", "2", row$("Nums", 2, "k")
ok "int key compared after conversion", NOT insertInto("Nums", "", "'1.0', 'c'")
ok "autoincrement key needs no value", createTable("Auto", "id primary:autoincrement:int, v text")
ok "autoincrement inserts", insertInto("Auto", "v", "'a'; 'b'")

PRINT "commit"
autocommitBefore = IniDisableAutoCommit
ok "commit", commit
ok "commit keeps autocommit setting", IniDisableAutoCommit = autocommitBefore
IniClose
ok "reload from disk", loadDatabase(DB, count$)
same "table count on disk", "4", count$

PRINT "overwrite and drop with pending changes"
ok "uncommitted change", createTable("Pending", "a text")
ok "overwrite database", createDatabase(DB, "")
same "overwritten database is empty", "0", ReadSetting("", "database", "tableindex")
ok "uncommitted change", createTable("Pending", "a text")
ok "drop database", dropDatabase(DB, "")
ok "file gone after drop", NOT _FILEEXISTS(DB + ".ini")

PRINT "sample database (kept as sample.ini)"
IF _FILEEXISTS("sample.ini") THEN KILL "sample.ini"
ok "create", createDatabase("sample", "")
ok "Customers", createTable("Customers", "id primary:autoincrement:int, name text(20), city text, credit float")
ok "Products", createTable("Products", "sku primary:text(8), title text, price float, stock int")
ok "insert customers", insertInto("Customers", "name, city, credit", "'Ann Lee', 'Berlin', 120.5; 'Bob Diaz', 'Paris', 0; 'Cid Moreau', 'Rome', 42; 'Dee Okafor', 'Oslo\, NO', 7.25")
ok "insert products", insertInto("Products", "", "'A-100', 'Desk lamp', 24.9, 12; 'B-200', 'Notebook', 3.5, 140; 'C-300', 'Stapler', 8, 0")
ok "update", update("Customers", "credit = 15", "name = 'Bob Diaz'")
ok "delete (marked, not packed)", deleteFrom("Products", "stock<1")
ok "commit", commit
ok "select", selectFrom("Customers", "name, credit", "credit>10")
same "selected", "Ann Lee=120.5;Cid Moreau=42;Bob Diaz=15", sortedPairs$
QBSQL_verbose = -1
PRINT
r = selectFrom("Customers", "*", "")
r = selectFrom("Products", "sku, title, price", "")
QBSQL_verbose = 0
IniClose

PRINT "QBSQL_IsComplete"
ok "plain line", QBSQL_IsComplete("SELECT * FROM T")
ok "open bracket", NOT QBSQL_IsComplete("CREATE TABLE T (a INT,")
ok "open bracket, no comma", NOT QBSQL_IsComplete("CREATE TABLE T (")
ok "closed bracket", QBSQL_IsComplete("CREATE TABLE T (a INT, b TEXT)")
ok "open quote", NOT QBSQL_IsComplete("INSERT INTO T VALUES ('it''s")
ok "closed quote with ''", QBSQL_IsComplete("INSERT INTO T VALUES ('it''s')")
ok "bracket inside quotes", QBSQL_IsComplete("SELECT * FROM T WHERE a = '('")
ok "trailing comma", NOT QBSQL_IsComplete("INSERT INTO T VALUES (1), ")
ok "comma inside quotes at the end", NOT QBSQL_IsComplete("SELECT * FROM T WHERE a = ',")
ok "extra closing bracket runs", QBSQL_IsComplete("SELECT )")

PRINT "QBSQL_Execute"
ok "unknown command", NOT QBSQL_Execute("FROB things")
ok "empty command", QBSQL_Execute("  ")
ok "create database", QBSQL_Execute("CREATE DATABASE prompt-test;")
ok "create database if not exists opens it", QBSQL_Execute("CREATE DATABASE IF NOT EXISTS prompt-test")
ok "create table, SQL style", QBSQL_Execute("create table People (id INTEGER PRIMARY KEY AUTOINCREMENT, name VARCHAR(10), city text, age int)")
same "translated types", "int/text(10)/text/int", ReadSetting("", "table-1", "column-1-type") + "/" + ReadSetting("", "table-1", "column-2-type") + "/" + ReadSetting("", "table-1", "column-3-type") + "/" + ReadSetting("", "table-1", "column-4-type")
same "primary key", "1", ReadSetting("", "table-1", "primarykey")
ok "autoincrement", isAutoincrement("table-1", 1)
ok "create table if not exists", QBSQL_Execute("CREATE TABLE IF NOT EXISTS People (x text)")
ok "existing table untouched", ReadSetting("", "database", "tablecount") = "1"
ok "create table, library style", QBSQL_Execute("CREATE TABLE Notes (id primary:autoincrement:int, body text)")
ok "bad create table", NOT QBSQL_Execute("CREATE TABLE Broken")
ok "insert several", QBSQL_Execute("INSERT INTO People (name, city, age) VALUES ('Ann', 'Berlin', 34), ('Bob', 'Paris, FR', 27), ('Cid', 'Rome', 41);")
same "comma inside quotes", "Paris, FR", row$("People", 2, "city")
ok "insert all columns", QBSQL_Execute("insert into People values ('Dee', 'O''Hare; IL', 19)")
same "semicolon and '' inside quotes", "O'Hare; IL", row$("People", 4, "city")
ok "insert without brackets", QBSQL_Execute("INSERT INTO Notes VALUES 'select from where'")
same "keywords inside quotes", "select from where", row$("Notes", 1, "body")
IniDisableAutoCommit = 0 'autocommit on, as by default
ok "insert with autocommit on", QBSQL_Execute("INSERT INTO Notes VALUES 'saved'")
ok "autocommit still on after Execute", IniDisableAutoCommit = 0
ok "Execute saved the command", fileContains("prompt-test.ini", "body=saved")
QBSQL_Initialize
ok "insert with autocommit off", QBSQL_Execute("INSERT INTO Notes VALUES 'pending'")
ok "autocommit still off after Execute", IniDisableAutoCommit <> 0
ok "not saved with autocommit off", NOT fileContains("prompt-test.ini", "body=pending")
ok "backup with pending changes", QBSQL_Execute("BACKUP DATABASE prompt-test TO pending-copy.ini")
ok "backup includes pending changes", fileContains("pending-copy.ini", "body=pending")
KILL "pending-copy.ini"
ok "bad VALUES", NOT QBSQL_Execute("INSERT INTO People VALUES ('a', 'b', 1) junk")
ok "unclosed bracket", NOT QBSQL_Execute("INSERT INTO People VALUES ('a', 'b', 1")
ok "select with AND", QBSQL_Execute("SELECT name, age FROM People WHERE age > 20 AND city <> 'Rome'")
same "selected", "Ann,34|Bob,27", resultRows$
ok "select *", QBSQL_Execute("select * from People")
same "select * rows", "4", num$(QBSQL_ResultRows)
ok "value containing AND", QBSQL_Execute("SELECT name FROM People WHERE city = 'Paris, FR' AND name='Bob'")
same "AND inside quotes ignored", "Bob", resultRows$
ok "prompt OR", QBSQL_Execute("SELECT name FROM People WHERE age > 40 OR city LIKE 'Paris%'")
same "prompt OR rows", "Bob|Cid", resultRows$
ok "prompt brackets and NOT", QBSQL_Execute("SELECT name FROM People WHERE (age < 20 OR age > 40) AND NOT name = 'Cid' ORDER BY name")
same "prompt bracket rows", "Dee", resultRows$
ok "prompt bad brackets refused", NOT QBSQL_Execute("SELECT name FROM People WHERE (age < 20")
ok "prompt >=", QBSQL_Execute("SELECT name FROM People WHERE age >= 34")
same "prompt >= rows", "Ann|Cid", resultRows$
ok "prompt <=", QBSQL_Execute("SELECT name FROM People WHERE age <= 27;")
same "prompt <= rows", "Bob|Dee", resultRows$
ok "prompt LIKE", QBSQL_Execute("SELECT name FROM People WHERE name LIKE 'd%'")
same "prompt LIKE rows", "Dee", resultRows$
ok "prompt NOT LIKE AND <", QBSQL_Execute("SELECT name FROM People WHERE name NOT LIKE '%e%' AND age < 40")
same "prompt NOT LIKE rows", "Ann|Bob", resultRows$
ok "prompt LIKE with comma in quotes", QBSQL_Execute("SELECT name FROM People WHERE city LIKE '%, %'")
same "prompt LIKE comma rows", "Bob", resultRows$
ok "prompt ORDER BY DESC", QBSQL_Execute("SELECT name FROM People ORDER BY age DESC")
same "prompt ordered", "Cid|Ann|Bob|Dee", resultRows$
ok "prompt WHERE, ORDER BY, LIMIT", QBSQL_Execute("SELECT name FROM People WHERE age > 20 ORDER BY name DESC LIMIT 2")
same "prompt limited", "Cid|Bob", resultRows$
ok "prompt LIMIT OFFSET", QBSQL_Execute("select name from People order by age limit 2 offset 1;")
same "prompt offset", "Bob|Ann", resultRows$
ok "prompt LIMIT alone", QBSQL_Execute("SELECT name FROM People LIMIT 1")
same "prompt LIMIT alone rows", "Ann", resultRows$
ok "prompt COUNT(*)", QBSQL_Execute("SELECT COUNT(*) FROM People")
same "prompt count", "4", resultRows$
ok "prompt COUNT(*) WHERE", QBSQL_Execute("select count(*) from People where city like '%, %'")
same "prompt count where", "1", resultRows$
ok "prompt keywords inside quotes", QBSQL_Execute("SELECT name FROM People WHERE city = 'x order by limit 1' ORDER BY name")
same "prompt quoted keywords rows", "0", num$(QBSQL_ResultRows)
ok "bad LIMIT refused", NOT QBSQL_Execute("SELECT name FROM People LIMIT x")
ok "negative LIMIT refused", NOT QBSQL_Execute("SELECT name FROM People LIMIT -1")
ok "LIMIT with junk refused", NOT QBSQL_Execute("SELECT name FROM People LIMIT 1 2")
ok "ORDER without BY refused", NOT QBSQL_Execute("SELECT name FROM People ORDER age")
ok "empty ORDER BY refused", NOT QBSQL_Execute("SELECT name FROM People ORDER BY")
ok "clauses out of order refused", NOT QBSQL_Execute("SELECT name FROM People LIMIT 1 WHERE age > 1")
ok "ORDER BY after LIMIT refused", NOT QBSQL_Execute("SELECT name FROM People LIMIT 1 ORDER BY name")
ok "prompt text primary key", QBSQL_Execute("CREATE TABLE Tags (tag VARCHAR(10) PRIMARY KEY, uses INT)")
ok "prompt unique tags", QBSQL_Execute("INSERT INTO Tags VALUES ('red', 1), ('blue', 2)")
ok "prompt duplicate tag refused", NOT QBSQL_Execute("INSERT INTO Tags VALUES ('red', 3)")
ok "prompt update to taken tag refused", NOT QBSQL_Execute("UPDATE Tags SET tag = 'red' WHERE tag = 'blue'")
ok "SELECT without FROM refused", NOT QBSQL_Execute("SELECT name People")
ok "update", QBSQL_Execute("UPDATE People SET city = 'Lyon, FR', age = 28 WHERE name = 'Bob'")
same "updated", "Lyon, FR/28", row$("People", 2, "city") + "/" + row$("People", 2, "age")
ok "delete", QBSQL_Execute("DELETE FROM People WHERE age < 20")
same "deleted", "3", num$(recordCount("People"))
ok "describe", QBSQL_Execute("DESCRIBE People")
ok "describe missing table", NOT QBSQL_Execute("DESC Nope")
ok "tables", QBSQL_Execute("SHOW TABLES")
ok "pack", QBSQL_Execute("PACK")
ok "commit", QBSQL_Execute("COMMIT")
ok "backup", QBSQL_Execute("BACKUP DATABASE prompt-test TO prompt-copy.ini")
ok "backup file", _FILEEXISTS("prompt-copy.ini")
ok "truncate", QBSQL_Execute("TRUNCATE TABLE People")
same "truncated", "0", num$(recordCount("People"))
ok "drop table", QBSQL_Execute("DROP TABLE Notes")
ok "use backup", QBSQL_Execute("USE prompt-copy")
ok "backup has data", QBSQL_Execute("SELECT name FROM People")
same "backup rows", "Ann|Bob|Cid", resultRows$
ok "use missing database", NOT QBSQL_Execute("USE no-such-db")
ok "drop database", QBSQL_Execute("DROP DATABASE prompt-copy")
ok "drop database", QBSQL_Execute("DROP DATABASE 'prompt-test'")
ok "files gone", NOT _FILEEXISTS("prompt-copy.ini") AND NOT _FILEEXISTS("prompt-test.ini")

PRINT
PRINT passed; "passed,"; failed; "failed"
IF failed THEN SYSTEM 1
SYSTEM

testError:
'print runtime errors instead of opening QB64's error dialog
PRINT "  FAIL: runtime error"; ERR; "("; _ERRORMESSAGE$; ") on line"; _ERRORLINE
failed = failed + 1
PRINT passed; "passed,"; failed; "failed"
SYSTEM 1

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

FUNCTION num$ (value AS LONG)
    num$ = LTRIM$(STR$(value))
END FUNCTION

FUNCTION resultRow$ (r AS LONG)
    'one row of the last selectFrom, comma-separated
    DIM c AS LONG, line$
    FOR c = 1 TO QBSQL_ResultColumns
        IF c > 1 THEN line$ = line$ + ","
        line$ = line$ + QBSQL_Result$(r, c)
    NEXT
    resultRow$ = line$
END FUNCTION

FUNCTION resultRows$
    'all rows of the last selectFrom: columns joined by commas, rows by |
    DIM r AS LONG, line$
    FOR r = 1 TO QBSQL_ResultRows
        IF r > 1 THEN line$ = line$ + "|"
        line$ = line$ + resultRow$(r)
    NEXT
    resultRows$ = line$
END FUNCTION

FUNCTION sortedPairs$
    'rows of a two-column result as col1=col2, sorted by col2 numerically, descending
    DIM r AS LONG, best AS LONG, line$
    REDIM used(1 TO QBSQL_ResultRows) AS _BYTE
    DO
        best = 0
        FOR r = 1 TO QBSQL_ResultRows
            IF used(r) = 0 THEN
                IF best = 0 THEN
                    best = r
                ELSEIF VAL(QBSQL_Result$(r, 2)) > VAL(QBSQL_Result$(best, 2)) THEN
                    best = r
                END IF
            END IF
        NEXT
        IF best = 0 THEN EXIT DO
        used(best) = -1
        IF LEN(line$) THEN line$ = line$ + ";"
        line$ = line$ + QBSQL_Result$(best, 1) + "=" + QBSQL_Result$(best, 2)
    LOOP
    sortedPairs$ = line$
END FUNCTION

FUNCTION fileContains%% (file$, text$)
    DIM f AS LONG, a$
    IF NOT _FILEEXISTS(file$) THEN EXIT FUNCTION
    f = FREEFILE
    OPEN file$ FOR BINARY AS #f
    a$ = SPACE$(LOF(f))
    GET #f, 1, a$
    CLOSE #f
    fileContains%% = INSTR(a$, text$) > 0
END FUNCTION

FUNCTION tableId$ (table$)
    DIM index$
    IF tableExists(table$, index$) THEN tableId$ = index$
END FUNCTION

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
