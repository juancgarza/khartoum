// Optional node-postgres smoke test. The Python suite sets the temporary port.
const {Client} = require('pg');
const assert = require('node:assert/strict');
async function test(){
  const client=new Client({host:'127.0.0.1',port:Number(process.argv[2]),database:'vault',user:'local',connectionTimeoutMillis:4000,query_timeout:6000});
  await client.connect();
  try{
    await client.query("CREATE TABLE races (id INTEGER PRIMARY KEY, name TEXT, cost REAL, data BLOB)");
    const insert='INSERT INTO races(name,cost,data) VALUES($1,$2,$3) RETURNING id,name';
    for(const [name,cost,data] of [["Sir O'Brien; --🐴",15.5,Buffer.from([0x00,0xff,0x10])],['dark star',22.5,null]]){
      const result=await client.query({name:'new-race',text:insert,values:[name,cost,data]});
      assert.equal(result.rowCount,1);
      assert.equal(result.rows[0].name,name);
    }
    const q={name:'price-list',text:'SELECT id, name, cost, data FROM races WHERE cost >= $1 ORDER BY id',values:[10]};
    const first=await client.query(q);
    assert.equal(first.rows.length,2);
    assert.equal(first.rows[0].cost,15.5);
    assert.deepEqual(first.rows[0].data,Buffer.from([0,255,16]));
    assert.equal(first.rows[1].data,null);
    const second=await client.query({...q,values:[20]});
    assert.equal(second.rows[0].name,'dark star');
    await client.query('BEGIN');
    await client.query('UPDATE races SET cost=$1 WHERE name=$2',[100,'dark star']);
    await client.query('ROLLBACK');
    const price=await client.query('SELECT cost FROM races WHERE name=$1',['dark star']);
    assert.equal(price.rows[0].cost,22.5);
    await assert.rejects(client.query('SELECT * FROM nonexistent WHERE x=$1',[1]));
    const restored=await client.query('SELECT name FROM races WHERE id=$1',[2]);
    assert.equal(restored.rows[0].name,'dark star');
    console.log('Node pg named statements, RETURNING, typed result, transaction and Sync recovery OK');
  }finally{await client.end()}
}
test().catch(error=>{console.error(error);process.exitCode=1});
