// Local terminal administration only; stop the web server before running.
const {DatabaseSync}=require('node:sqlite');
const {randomBytes,createHash}=require('node:crypto');
const path=require('node:path');
const fs=require('node:fs');
const db=new DatabaseSync(path.join(__dirname,'.slidivo-beta-data','accounts.sqlite'));
const cmd=process.argv[2];
const start=()=>Number(db.prepare("SELECT value FROM beta_settings WHERE key='start'").get()?.value||0);
db.exec('CREATE TABLE IF NOT EXISTS beta_test_invites(token TEXT PRIMARY KEY, expires INTEGER NOT NULL, used INTEGER NOT NULL DEFAULT 0, revoked INTEGER NOT NULL DEFAULT 0)');
if(cmd==='backup'){
 const folder=path.join(__dirname,'.slidivo-backups');fs.mkdirSync(folder,{recursive:true,mode:0o700});
 const dest=path.join(folder,'accounts-'+Date.now()+'.sqlite');
 db.prepare('VACUUM INTO ?').run(dest);console.log('Backup created:',dest);
}else if(['backups','backup-check','backup-clean'].includes(cmd)){
 const folder=path.join(__dirname,'.slidivo-backups');
 const now=Date.now(), limit=30*86400000;
 if(fs.existsSync(folder)&&!fs.lstatSync(folder).isDirectory())throw Error('Invalid backup folder');
 const entries=fs.existsSync(folder)?fs.readdirSync(folder,{withFileTypes:true}):[];
 const copies=entries.filter(e=>e.isFile()&&/^accounts-\d{13}\.sqlite$/.test(e.name)).map(e=>{
  const file=path.join(folder,e.name), st=fs.lstatSync(file), created=Number(e.name.slice(9,-7));
  if(!st.isFile()||st.isSymbolicLink()||!Number.isSafeInteger(created))throw Error('Invalid backup entry');
  return {file,name:e.name,bytes:st.size,created,ageDays:Math.floor((now-created)/86400000),old:now-created>=limit&&now-st.mtimeMs>=limit};
 }).sort((a,b)=>a.created-b.created);
 if(cmd==='backups')console.table(copies.map(({name,bytes,ageDays,old})=>({name,bytes,ageDays,old})));
 if(cmd==='backup-check'){
  for(const c of copies){let copy;try{copy=new DatabaseSync(c.file,{readOnly:true});const rows=copy.prepare('PRAGMA integrity_check').all();const ok=rows.length===1&&Object.values(rows[0])[0]==='ok';console.log(c.name,ok?'ok':'FAILED');if(!ok)process.exitCode=1;}catch(e){console.log(c.name,'FAILED');process.exitCode=1;}finally{copy?.close();}}
 }
 if(cmd==='backup-clean'){
  const confirm=process.argv.length===4&&process.argv[3]==='--confirm';
  if(process.argv.length>3&&!confirm)throw Error('Unknown arguments');
  const old=copies.filter(c=>c.old);console.table(old.map(({name,bytes,ageDays})=>({name,bytes,ageDays})));
  if(confirm){for(const c of old){const st=fs.lstatSync(c.file);if(!st.isFile()||st.isSymbolicLink()||now-st.mtimeMs<limit)throw Error('Backup changed');fs.unlinkSync(c.file);console.log('Removed:',c.name);}}else console.log('Preview only. Use --confirm to remove listed copies.');
 }
 console.log('Recognized backups:',copies.length);
}else if(cmd==='stop'){
 db.exec('BEGIN IMMEDIATE');try{db.prepare("INSERT OR REPLACE INTO beta_settings VALUES('stopped','1')").run();db.exec('DELETE FROM beta_invites; UPDATE beta_test_invites SET revoked=1 WHERE used=0; DELETE FROM sessions; COMMIT');}catch(e){db.exec('ROLLBACK');throw e;}console.log('Beta stopped.');
}else if(cmd==='revoke-invites'){console.log({revoked:db.prepare('DELETE FROM beta_invites').run().changes});
}else if(['test-invite','test-invite-expired'].includes(cmd)){
 if(start()||db.prepare("SELECT 1 FROM beta_settings WHERE key='stopped'").get())throw Error('Beta already started or stopped');
 const code=randomBytes(24).toString('hex');
 db.prepare('INSERT INTO beta_test_invites(token,expires) VALUES(?,?)').run(createHash('sha256').update(code).digest('hex'),Date.now()+(cmd==='test-invite'?7*86400000:-1000));console.log(code);
}else if(cmd==='revoke-test-invites'){
 console.log({revoked:db.prepare('UPDATE beta_test_invites SET revoked=1 WHERE used=0 AND revoked=0').run().changes});
}else if(cmd==='invite-stats'){
 console.log(db.prepare('SELECT count(*) total,coalesce(sum(used),0) used,coalesce(sum(revoked),0) revoked,coalesce(sum(CASE WHEN used=0 AND revoked=0 AND expires<=? THEN 1 ELSE 0 END),0) expired FROM beta_test_invites').get(Date.now()));
}else if(cmd==='start'){
 if(start()||db.prepare("SELECT 1 FROM beta_settings WHERE key='stopped'").get())throw Error('Beta already started or stopped');
 db.prepare('INSERT INTO beta_settings VALUES(?,?)').run('start',String(Date.now()));
 console.log('Beta started for 30 days.');
}else if(cmd==='invite'){
 const end=start()+30*86400000;if(!start()||Date.now()>=end||db.prepare("SELECT 1 FROM beta_settings WHERE key='stopped'").get())throw Error('Beta inactive');
 const code=randomBytes(24).toString('hex');
 db.prepare('INSERT INTO beta_invites VALUES(?,?)').run(createHash('sha256').update(code).digest('hex'),Math.min(end,Date.now()+7*86400000));console.log(code);
}else if(cmd==='stats'){
 const t=start(),n=Date.now();const phase=db.prepare("SELECT 1 FROM beta_settings WHERE key='stopped'").get()?'stopped':!t||n<t?'inactive':n<t+30*86400000?'active':n<t+44*86400000?'recovery':'expired';console.log({phase,recoveryEnd:t?new Date(t+44*86400000).toISOString():null,start:t?new Date(t).toISOString():null,end:t?new Date(t+30*86400000).toISOString():null,accounts:db.prepare('SELECT count(*) n FROM users').get().n,aiAttempts:db.prepare('SELECT coalesce(sum(used),0) n FROM quota').get().n,feedback:db.prepare('SELECT count(*) n,avg(rating) average FROM beta_feedback').get()});
}else if(cmd==='feedback'){for(const r of db.prepare('SELECT rating,message,created FROM beta_feedback ORDER BY id DESC').all())console.log(JSON.stringify(r));}
else if(cmd==='test-feedback'){for(const r of db.prepare('SELECT rating,message,created FROM beta_test_feedback ORDER BY id DESC').all())console.log(JSON.stringify(r));}
else console.log('Commands: backup, backups, backup-check, backup-clean [--confirm], stop, revoke-invites, start, invite, stats, feedback, test-feedback, test-invite, test-invite-expired, revoke-test-invites, invite-stats');
db.close();
