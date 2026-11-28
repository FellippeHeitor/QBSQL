# QBSQL

A small database manager for [QB64](https://qb64.com), loosely modelled on SQL and built on top of the
[INI-Manager](https://github.com/FellippeHeitor/INI-Manager) library. Each database is a single `.ini` file you can read and edit by hand.

> **Status: prototype.** Started in 2019. It supports creating, selecting, inserting, updating,
> deleting and purging data, from QB64 code or from an SQL-like command prompt.
> See [Known issues](#known-issues).

## Requirements

- QB64
- INI-Manager v2.0 checked out **next to** this repository. QBSQL includes it with a relative path. Versions without the section index (added after v2.0) work too, but get slow past a few hundred rows.

  ```
  parent/
  ├── INI-Manager/
  │   ├── ini.bi
  │   └── ini.bm
  └── QBSQL/
      ├── QBSQL.bas     the command prompt
      ├── qbsql.bi      include at the top of your program
      ├── qbsql.bm      include at the end of your program
      └── tests/
  ```

## Command prompt

Compile `QBSQL.bas` and run it, optionally with a database name to open: `QBSQL shop`.

```
qbsql> CREATE DATABASE shop
qbsql> CREATE TABLE Customers (id INT PRIMARY KEY AUTOINCREMENT, name TEXT(30), city TEXT, credit FLOAT)
qbsql> INSERT INTO Customers (name, city, credit) VALUES ('Ann', 'Berlin', 12.5), ('Bob', 'Paris, FR', 3)
qbsql> SELECT name, credit FROM Customers WHERE credit > 5 AND city <> 'Rome'
name | credit
-----+-------
Ann  | 12.5
1 record selected.
qbsql> EXIT
```

| Command | |
|---|---|
| `CREATE DATABASE [IF NOT EXISTS] name` | Creates and opens a database. |
| `USE name` (or `LOAD name`) | Opens a database. |
| `DROP DATABASE name` | Deletes the database file. |
| `BACKUP DATABASE name TO file` | Copies the database file. |
| `CREATE TABLE [IF NOT EXISTS] t (col type [PRIMARY KEY] [AUTOINCREMENT], ...)` | Types: `INT`, `FLOAT`, `TEXT`, `TEXT(n)`. `INTEGER`, `VARCHAR(n)`, `CHAR(n)`, `REAL` and `DOUBLE` are converted to these. |
| `DROP TABLE t`, `TRUNCATE TABLE t` | |
| `TABLES` (or `SHOW TABLES`), `DESCRIBE t` | List tables, or the columns of one table. |
| `SELECT * \| col, col \| COUNT(*) FROM t [WHERE ...] [ORDER BY col [ASC\|DESC], ...] [LIMIT n [OFFSET m]]` | Clauses go in this order. `ORDER BY` can use columns that aren't selected. |
| `INSERT INTO t [(col, col)] VALUES (v, v)[, (v, v)...]` | |
| `UPDATE t SET col = v[, col = v] [WHERE ...]` | |
| `DELETE FROM t [WHERE ...]` | |
| `PACK` | Permanently removes deleted rows and tables. |
| `COMMIT` | Saves changes. The prompt saves after every command anyway. |
| `HELP`, `EXIT` (or `QUIT`) | `EXIT` saves and leaves. |

Keywords aren't case-sensitive, and a trailing `;` is ignored. `WHERE` conditions can be combined with `AND`, `OR`, `NOT` and brackets (see [`WHERE` syntax](#where-syntax)). Put text values in single quotes; inside them, commas, semicolons and keywords are taken literally, and `''` stands for a quote.

A command continues on the next line (the prompt shows `...>`) while a quote or bracket is still open, or when the line ends with a comma. The lines are joined with a space. So a long `CREATE TABLE` or `INSERT ... VALUES` list can be spread out:

```
qbsql> CREATE TABLE Pets (
   ...>     id INT PRIMARY KEY AUTOINCREMENT,
   ...>     name TEXT
   ...> )
```

Any other line runs as soon as you press Enter, so `SELECT name` followed by `FROM Pets` on a new line doesn't work.

You can also pipe a script in: `QBSQL < script.sql`. End the script with `EXIT`, or the prompt keeps waiting for input. A quote left open swallows the lines after it, including `EXIT`.

Programs can run the same commands with `QBSQL_Execute("SELECT ...")`, which returns `-1` on success. With autocommit on (the default), it saves the database once, when the command finishes. After `QBSQL_Initialize`, changes stay in memory until `commit`.

## Using QBSQL in your program

```basic
'$include:'qbsql.bi'

QBSQL_verbose = -1   ' optional: print a status message after every command
QBSQL_Initialize     ' optional: keep changes in memory until commit

' ... your code ...

'$include:'qbsql.bm'
```

## Quick example

```basic
result = createDatabase("shop", "")
result = createTable("Customers", "id primary:autoincrement:int,name text(30),city text,credit float")

result = insertInto("Customers", "name,city", "'Ann','Berlin';'Bob','Paris'")
result = insertInto("Customers", "", "'Cid','Rome',10.5")          ' all non-autoincrement columns, in order

result = update("Customers", "city='Frankfurt'", "name='Ann'")
result = deleteFrom("Customers", "credit<5,city<>'Rome'")         ' comma = AND

result = selectFrom("Customers", "name, credit", "credit>5")
FOR r = 1 TO QBSQL_ResultRows
    PRINT QBSQL_Result$(r, 1), QBSQL_Result$(r, 2)
NEXT

result = pack                                                       ' purge deleted rows
result = commit
```

Every function returns `-1` on success and `0` on failure. When `QBSQL_verbose` is set, it also prints a status message.

## Tests

```sh
tests/run-tests.sh ~/git/QB64pe     # path to your QB64-PE folder
```

This compiles `QBSQL.bas` and `tests/qbsql-tests.bas`, then runs the tests in `tests/_bin`.
The tests leave a small example database there, `tests/_bin/sample.ini`, to show what the file looks like.
They also run the compiled prompt with a short piped script.

## API

### Database

| Function | Description |
|---|---|
| `createDatabase(name$, option$)` | Creates `name.ini`. An existing database is overwritten unless `option$ = "IF NOT EXISTS"`. |
| `loadDatabase(name$, tableCount$)` | Opens an existing database and returns its table count in `tableCount$`. |
| `dropDatabase(name$, option$)` | Deletes the database file. |
| `backupDatabase(name$, destination$)` | Saves pending changes, then copies the database file byte for byte to `destination$`. |
| `commit` | Writes pending changes to disk. Autocommit stays as it was. |
| `QBSQL_Initialize` | Turns off INI-Manager's autocommit so changes stay in memory until `commit`. |
| `pack` | Permanently removes rows and tables marked as deleted. |

`.ini` is added to database names automatically.

### Tables

| Function | Description |
|---|---|
| `createTable(table$, definition$)` | Defines columns as `name type`, separated by commas. Nothing is written if the definition is invalid. |
| `dropTable(table$)` | Marks the table and all its rows as deleted. |
| `truncateTable(table$)` | Marks all rows as deleted and resets autoincrement counters. |
| `tableExists(table$, index$)` | Returns whether an active table exists, and its internal ID in `index$`. |
| `recordCount&(table$)` | Number of live rows. |
| `recordMax&(table$)` | Highest row ID ever assigned. |

**Column types**

| Type | Stored as |
|---|---|
| `int` | `INT(VAL(value))` |
| `float` | `VAL(value)` |
| `text(n)` | Cut to *n* characters |
| `text` or anything else | Unchanged |

**Constraints** are prefixes on the type and can be combined in any order:

- `primary:`: marks the primary key. Only one column can have it. Unless it's also `autoincrement:`, every insert must give it a value, text keys can't be empty, and no two live rows may share a value. Values are compared after conversion to the column's type, so `'1.0'` and `1` are the same `int` key, and text keys are case-sensitive. An `update` that sets the key must match at most one row. Deleted rows don't count, so their keys can be used again. Each check reads the key of every row in the table.
- `autoincrement:`: the column is filled in automatically and can't be set by hand. It must be `int`.

Column names are case-insensitive, so `Name` and `name` can't both be used. `state` is reserved: every row uses it to flag deleted rows.

### Rows

| Function | Example |
|---|---|
| `insertInto(table$, columns$, values$)` | `insertInto("T", "a, b", "'x','y'; 'z','w'")` |
| `update(table$, set$, where$)` | `update("T", "a='new', b=2", "id=1")` |
| `deleteFrom(table$, where$)` | `deleteFrom("T", "a='x'")` |
| `selectFrom(table$, columns$, where$)` | `selectFrom("T", "b, a", "a='x'")` |
| `selectRows(table$, columns$, where$, orderBy$, offset&, limit&)` | `selectRows("T", "a", "", "b DESC, a", 0, 10)` |

`selectFrom` returns matching rows in the order they were inserted. An empty `columns$`, or `*`, selects every column in schema order. `COUNT(*)` as `columns$` returns one row with one column, `COUNT(*)`, holding the number of matching rows.

`selectRows` does the same, then sorts and trims the result:

- `orderBy$` lists columns, each optionally followed by `ASC` or `DESC`, separated by commas. `int` and `float` columns sort by value, and text columns sort as text, case-sensitive. Rows that tie keep their insertion order. An empty `orderBy$` keeps insertion order.
- `offset&` skips that many rows, then `limit&` keeps at most that many. A negative `limit&` means no limit. `selectFrom(t, c, w)` is `selectRows(t, c, w, "", 0, -1)`.

The result stays available until the next `selectFrom` or `selectRows`:

| Variable | Contents |
|---|---|
| `QBSQL_ResultRows`, `QBSQL_ResultColumns` | Number of rows and columns |
| `QBSQL_Result$(0, c)` | Name of column `c` |
| `QBSQL_Result$(r, c)` | Value of column `c` in row `r` |
| `QBSQL_ResultId&(r)` | Internal ID of row `r` |

With `QBSQL_verbose` set, `selectFrom` also prints the result as a table. Call `printResult` to print it again.

Value syntax:

- Items are separated by `,`. Spaces around items, names and values are ignored. Put a value in single quotes to keep its spaces.
- In `insertInto`, records are separated by `;`. Every record is checked before any is written.
- Single quotes around a value are optional and are removed.
- Write a comma inside a value as `\,` and a semicolon as `\;`. Inside single quotes, `''` stands for one quote.
- An empty `columns$` means "every non-autoincrement column, in schema order".
- `insertInto` and `update` convert values to the column's type.

### `WHERE` syntax

- Conditions are `column<op>value`, combined with `AND`, `OR`, `NOT` and brackets: `credit > 10 OR (city = 'Rome' AND NOT name LIKE 'C%')`. A comma means `AND`, so `a=1, b=2` is `a=1 AND b=2`.
- `NOT` binds tightest, then `AND` (and commas), then `OR`.
- The words `AND`, `OR` and `NOT`, and brackets, are operators outside quotes. Put a value in quotes if it contains them.
- Operators are `=`, `<>` (or `!=`), `<`, `>`, `<=`, `>=`, `LIKE` and `NOT LIKE`. Write `LIKE` with spaces around it: `name LIKE 'A%'`.
- On `int` and `float` columns, comparisons use the numeric value, so `credit=4.90` matches `4.9`. Empty values count as `0`.
- On text columns, comparisons use the text and are case-sensitive, so `city<'P'` finds cities that sort before `P`.
- `LIKE` ignores case. `%` matches any run of characters (including none), and `_` matches exactly one character. There is no escape for a literal `%` or `_`.
- An empty `where$` matches every row.

## File format

```ini
[database]
name=shop
tablecount=1          ; live tables
tableindex=1          ; highest table ID ever used

[tables]
1=Customers           ; table ID -> name

[table-1]             ; schema and counters
state=active
columns=3
columnsummary=/id/name/city/
recordcount=2         ; live rows
recordindex=2         ; highest row ID ever used
primarykey=1
column-1-name=id
column-1-type=int
column-1-autoincrement=2    ; last value used
column-2-name=name
column-2-type=text(30)
...

[table-1-1]           ; one section per row: table-<tableID>-<rowID>
state=active
id=1
name=Ann
city=Frankfurt
```

Table and row IDs are never reused. Deletes only set `state=deleted`. `pack` removes those sections later, much like dBase's `DELETE`/`PACK`.

## Known issues

- **`SELECT` has no joins, `GROUP BY`, `DISTINCT`, or aggregates other than `COUNT(*)`.**
- **The command prompt is basic.** Commands can only span lines while a quote or bracket is open or a line ends with a comma. There's no history or line editing.
- **`WHERE` is limited.** No `IN`, `BETWEEN` or `IS NULL`.
- **No rollback, locking or crash safety.** Each save rewrites the whole file.
- **Performance.** Reads are fast, but every write copies the whole database text in memory, so large inserts slow down as the file grows. On a recent Mac, with a four-column table: inserting 5,000 rows takes about 1.3 s and 10,000 rows about 5 s; a `SELECT ... WHERE` over 10,000 rows takes about 0.3 s. Without `QBSQL_Initialize`, each library call (not each command) saves the whole file, which is much slower for many small calls.

## License and author

Fellippe Heitor, 2019.
