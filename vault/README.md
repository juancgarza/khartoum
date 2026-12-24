# Vault

Vault is a small local data service written in Blood. It accepts HTTP, Redis RESP2 and PostgreSQL v3 on a single IPv4 loopback port. The SQL engine is the pinned Blood implementation of bsqlite. Bucket payloads live in content-addressed files beside the databases. The service needs no separate storage daemon.

Run `./launch.sh --demo` from the project root to use [Khartoum with the sample store](http://127.0.0.1:6390/_vault/app?demo=stable). All examples here use demo port **6390**. Use `./launch.sh` and port **6389** for a separate store. The bare `vault/vault` binary takes an optional port and uses `objects/` in its working directory. Only the launcher or `--app PATH` enables the browser application.

**For trusted local development.** There is no TLS, account system or password prompt. Anyone with access to the local port can use the key store, read the catalog and run SQL against the user database. Optional request signing only covers the S3 interface. Keep the listener on loopback. Do not forward the port or use production credentials. Use independent backups.

## One change through three clients

Try the read-only inspection steps against the demo.

```sh
curl -fsS http://127.0.0.1:6390/_vault/health
curl -fsS http://127.0.0.1:6390/s3/horse-sheets/Expenses.csv
redis-cli -p 6390 XREVRANGE s3:horse-sheets + - COUNT 1
psql 'postgresql://local@127.0.0.1:6390/catalog' -c 'SELECT bucket, object_key, bytes FROM objects ORDER BY bucket, object_key'
```

Save **Expenses.csv** from the worksheet. Repeat the last two commands. The latest event contains the same object key as the current version. In SQL, the read-only `streams` view exposes fields and the `stream_work` view exposes outstanding deliveries.

### HTTP and PostgreSQL SQL

The user database and catalog are separate. The user database is writable over `/_vault/execute`, `/_vault/tables` and PostgreSQL. The catalog is read-only over both interfaces. Use `Content-Type: application/json` on JSON endpoints.

```sh
base=http://127.0.0.1:6390
curl -fsS "$base/_vault/query" -H 'Content-Type: application/json' \
  -d '{"sql":"SELECT region, SUM(units) AS units FROM stable_sales WHERE price > ? GROUP BY region","params":[50]}'

curl -fsS "$base/_vault/execute" -H 'Content-Type: application/json' \
  -d '{"statements":[{"sql":"CREATE TABLE IF NOT EXISTS visits(id INTEGER PRIMARY KEY, horse TEXT)"},{"sql":"INSERT INTO visits(horse) VALUES (?) RETURNING id, horse","params":["Khartoum"]}]}'

psql 'postgresql://local@127.0.0.1:6390/vault' -c 'SELECT * FROM visits'
psql 'postgresql://local@127.0.0.1:6390/vault' \
  -c 'COPY (SELECT region, units FROM stable_sales) TO STDOUT WITH CSV HEADER'
```

| HTTP endpoint | Use |
|---|---|
| `GET /_vault/health` | Service status and demo flag |
| `GET /_vault/app` | Self-contained workbook when enabled |
| `GET /_vault/schema` | User tables, views and columns |
| `POST /_vault/query` | One read-only SELECT, WITH or VALUES statement |
| `POST /_vault/execute` | One SQL statement or an atomic `statements` array, including DML with RETURNING |
| `POST /_vault/tables` | Create, append or replace a table from column names, types and rows |
| `GET /_vault/database.sqlite` | Consistent snapshot of the user database up to 256 MiB |
| `POST /_vault/catalog` | Read versions, events, notifications, keys, pending deliveries, uploads and other metadata |
| `POST /_vault/redis` | One command in `{"args":["GET","stock:hay"]}`. Response is RESP2 bytes |

Use bound positional parameters. Scalars are strings, integers, real numbers, booleans or null. Binary values use `{"base64":"AAEC"}`. Read results contain `columns`, `rows`, `count`, `truncated` and `plan`. Writes report `changes` and `lastInsertId`. Use an explicit SQL LIMIT to bound the work of a query. The JSON display limit controls rows returned and defaults to 10,000 with a maximum of 50,000.

An example payload for `POST /_vault/tables` follows. Type names are TEXT, INTEGER, REAL, NUMERIC or BLOB.

```json
{
  "table": "daily_feed",
  "mode": "create",
  "columns": ["horse", "kg"],
  "types": ["TEXT", "REAL"],
  "rows": [["Khartoum", 4.5], ["Juniper", 3.75]]
}
```

A statement is limited to 128 KiB. Batches accept up to 5,000 statements. Table uploads accept up to 50,000 rows and 250,000 cells. SQL request and response bodies are bounded at 16 MiB. Vault manages the HTTP transaction and rolls back the whole batch on failure.

**PostgreSQL clients use SQLite SQL.** Select database `vault`, `data` or `postgres` for user data and `catalog` for the catalog. Use `SHOW TABLES` or query `sqlite_master`. The protocol supports simple queries, prepared statements, typed binds, text and common binary results, portal fetches and transaction recovery. Named statement and portal limits are 64 and 32. Prepared columns whose types cannot be inferred can initially be reported as text.

Use `BEGIN`, `SAVEPOINT`, `ROLLBACK TO`, `RELEASE`, `COMMIT` and `ROLLBACK` within a connection. Savepoints nest to 64 levels. On a statement error in a transaction, roll back to a valid savepoint or roll back the transaction. The first write acquires the writer. Other readers can read a committed image up to 64 MiB while it is held. A busy writer reports SQLSTATE 55P03 or HTTP 503. Disconnecting an unfinished writer rolls it back.

COPY accepts text or CSV over STDIN and STDOUT with configurable delimiter, null marker and header. COPY input and protocol messages are bounded at 16 MiB. Server file paths, programs, full PostgreSQL system catalogs, extensions, authentication and query cancellation are outside this implementation.

### Keys and Redis streams

```sh
redis-cli -p 6390 HGETALL horse:khartoum
redis-cli -p 6390 GET stock:hay
redis-cli -p 6390 XINFO STREAM s3:horse-sheets
redis-cli -p 6390 XGROUP CREATE s3:horse-sheets reviewer 0-0
redis-cli -p 6390 XREADGROUP GROUP reviewer desk COUNT 2 STREAMS s3:horse-sheets '>'
redis-cli -p 6390 XPENDING s3:horse-sheets reviewer - + 10
```

Use a new group name if `reviewer` already exists. `0-0` starts at the beginning and `'$'` starts with future entries. Acknowledge a processed ID with `XACK s3:horse-sheets reviewer ID`. A second consumer can recover idle work with `XAUTOCLAIM s3:horse-sheets reviewer backup 60000 0-0 COUNT 10`. Follow its returned cursor until `0-0`. Check the IDs of missing entries as well as transferred entries. Retrying work can deliver it more than once. Use the event ID to make downstream writes idempotent.

The browser posts `expectedConsumer` alongside `args` for XACK. Vault atomically clears only matching assignments. Plain Redis XACK follows group-level acknowledgement semantics. Consumer names identify workers and do not authenticate them.

- Database 0 supports binary string values, integer and floating counters, range operations, expiry, hashes, lists, sets, sorted sets, SCAN, pipelines and WATCH / MULTI / EXEC. Key names are nonempty UTF-8 up to 1,024 bytes without NUL. Each bulk value can contain up to 8 MiB. A command can contain 4,096 arguments and up to 16 MiB.
- The stream commands include XADD, XLEN, XRANGE, XREVRANGE, XDEL, XTRIM, XREAD, XGROUP, XINFO, XREADGROUP, XACK, XPENDING, XCLAIM and XAUTOCLAIM. Pending assignments, delivery counts and group positions persist. A trimmed payload can leave a pending row with `missing=1`. Deleting or expiring the key removes the associated groups.
- Blocking reads and transactions need a persistent TCP connection. Browser command submissions are stateless. XINFO provides stream and group metadata without the full Redis storage internals. Command option coverage is selective. There is no Redis scripting engine, cluster or Pub/Sub service.
- The small HTTP key API shares the same string values. Use `PUT /barn/label`, `GET /barn/label`, `HEAD /barn/label` and `DELETE /barn/label` for simple path keys. Set `X-Vault-TTL-Ms` on PUT for an expiration. `GET /` lists compatible names. Use Redis for collections and arbitrary valid key names.

### Object storage

Use a **path-style** S3 client with `http://127.0.0.1:6390/s3`. An unsigned demo supports simple HTTP GET and PUT. For signed testing, set both `VAULT_ACCESS_KEY` and `VAULT_SECRET_KEY` in the service environment to unique, disposable local values before launching. Use those same values in your client. Signing is optional and independent of the other interfaces.

```python
import os
import boto3
from botocore.client import Config

s3 = boto3.client(
    "s3", endpoint_url="http://127.0.0.1:6390/s3", region_name="us-east-1",
    aws_access_key_id=os.environ.get("VAULT_ACCESS_KEY", "demo"),
    aws_secret_access_key=os.environ.get("VAULT_SECRET_KEY", "local-only"),
    config=Config(signature_version="s3v4", s3={"addressing_style": "path"}),
)
bucket = "horse-sheets"
for item in s3.list_objects_v2(Bucket=bucket)["Contents"]:
    print(item["Key"], item["Size"])
print(s3.get_object(Bucket=bucket, Key="Expenses.csv")["Body"].read().decode())
```

Features include bucket management, prefixes and delimiters, pagination, GET and HEAD, conditional writes, byte ranges, server-side copy, bulk deletion, version IDs and delete markers, tagging, metadata, multipart uploads and part copying. The app can generate temporary signed links to the current key or a specific version. These links point at loopback and require the same running service. Treat them as private.

- Objects and completed multipart uploads are capped at 64 MiB. Each nonfinal part must be at least 5 MiB. A stopped upload can be resumed after a restart or explicitly aborted. Garbage collection retains active multipart parts.
- Vault checks supported content digests and checksums, including SHA-256, CRC32C and CRC64/NVME. An ETag is a conditional request token. A multipart ETag differs from the plain digest of the assembled payload.
- Local notifications use `QueueConfigurations` with `arn:aws:sqs:local:000000000000:NAME`. A matching create, removal or tagging operation adds an event to Redis key `s3:NAME` in the same catalog transaction. Prefix and suffix filters are supported. This queue stays local and never contacts SQS.
- SelectObjectContent reads a CSV or JSON document, JSON Lines or a gzip-compressed source. Query `S3Object` with a read-only statement, up to 50,000 input rows and 16 MiB uncompressed. The API returns framed records, statistics and completion events. Check [tests/select_object.py](tests/select_object.py) for request shapes and scan ranges.
- There is no IAM policy engine, remote bucket replication, production encryption service or claim of complete S3 compatibility.

## Operations

Vault serves up to 16 concurrent sessions. Idle network reads normally time out after 30 seconds. A long-running or blocked client occupies a session. Binary payloads and query results can be buffered in memory. Use bounded queries and small local data sets.

Only one process may own a store. `objects/data.db` contains user SQL tables and `objects/catalog.db` tracks keys, groups, uploads, versions and events. `objects/blobs/` holds deduplicated SHA-256-addressed content. Old versions and outstanding multipart parts can still reference a blob. Never edit these files under a running service.

Stop the server first. Run the following from the project root. Add `--demo` before the maintenance flag when using a demo store.

```sh
./launch.sh --check
./launch.sh --backup ./my-vault-backup
./launch.sh --verify-backup ./my-vault-backup
VAULT_DIR="$PWD/restored" ./launch.sh --restore ./my-vault-backup
VAULT_DIR="$PWD/restored" ./launch.sh --check
```

`--check` verifies the databases, object heads, referenced lengths and content digests, then reports unreferenced files. `--gc` also removes unreferenced blobs after verification. Review the report and retain a backup first.

A completed backup contains an `objects/` folder and a `VAULT_BACKUP` manifest. `--verify-backup` runs the integrity checks on that copy and checks the SHA-256 digest or recorded absence of the catalog, SQL database and demo marker. Older Vault 2 backups only recorded the blob count and total size. They still work, with a warning about the missing database checksums. Keep backups in a trusted location. Anyone who can replace a backup can replace its manifest.

The launcher stages a verified copy and refuses to overwrite an existing store. It uses GNU `mv -nT` on Linux. A database-only download excludes the catalog, bucket objects and Redis data. A Vault backup excludes browser storage.

See [Development](../DEVELOPMENT.md) for build instructions, test dependencies and client versions.
