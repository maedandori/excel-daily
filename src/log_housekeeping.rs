//! Bounded diagnostic log only. No workbook, state, config or pending XLL access.
use std::{fs,io::{Read,Seek,SeekFrom,Write},path::Path};
const LIMIT:u64=2*1024*1024;
fn plain(m:&fs::Metadata)->bool{
 if m.file_type().is_symlink(){return false}
 #[cfg(windows)]{use std::os::windows::fs::MetadataExt;if m.file_attributes()&0x400!=0{return false}}
 m.is_file()
}
pub fn append(path:&Path,line:&str)->std::io::Result<()>{
 #[cfg(windows)]
 let _guard={
  use std::os::windows::fs::OpenOptionsExt;
  let mut lock=path.as_os_str().to_os_string();lock.push(".lock");
  fs::OpenOptions::new().write(true).create(true).share_mode(0).open(lock)?
 };
 #[cfg(not(windows))]
 let _guard={static LOCK:std::sync::Mutex<()>=std::sync::Mutex::new(());LOCK.lock().unwrap()};
 let mut end=line.len().min(64*1024);while !line.is_char_boundary(end){end-=1}
 let line=&line[..end];
 match fs::symlink_metadata(path){
  Ok(m) if !plain(&m)=>return Err(std::io::Error::new(std::io::ErrorKind::InvalidData,"Not a regular log")),
  Ok(m) if m.len().saturating_add(line.len() as u64+1)>LIMIT=>{
   let mut f=fs::File::open(path)?;
   let keep=m.len().min(LIMIT/2);f.seek(SeekFrom::End(-(keep as i64)))?;
   let mut tail=Vec::new();f.take(keep).read_to_end(&mut tail)?;
   let start=if keep<m.len(){tail.iter().position(|&b|b==b'\n').map(|i|i+1).unwrap_or(tail.len())}else{0};
   let mut name=path.as_os_str().to_os_string();name.push(".trim");
   let tmp=std::path::PathBuf::from(name);
   let mut out=fs::OpenOptions::new().write(true).create_new(true).open(&tmp)?;
   let result=out.write_all(&tail[start..]).and_then(|_|out.sync_all());drop(out);
   if let Err(e)=result{let _=fs::remove_file(&tmp);return Err(e)}
   if let Err(e)=fs::rename(&tmp,path){let _=fs::remove_file(&tmp);return Err(e)}
  },
  Ok(_)=>(),
  Err(e) if e.kind()==std::io::ErrorKind::NotFound=>(),
  Err(e)=>return Err(e)
 }
 let mut f=fs::OpenOptions::new().create(true).append(true).open(path)?;
 writeln!(f,"{line}")
}
#[cfg(test)]
mod tests{
 use super::*;
 #[test]fn retains_recent_and_preserves_state(){
  let dir=std::env::temp_dir().join(format!("excel-daily-log-test-{}-{:?}",std::process::id(),std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).unwrap().as_nanos()));
  fs::create_dir(&dir).unwrap();let p=dir.join("excel-daily.log");
  fs::write(dir.join("settings.json"),"preserve").unwrap();
  let mut bytes=b"old line\n".repeat(LIMIT as usize/8);bytes.extend_from_slice(b"last error\n");fs::write(&p,bytes).unwrap();
  append(&p,"new version").unwrap();let s=fs::read_to_string(&p).unwrap();
  assert!(s.len()<=LIMIT as usize);assert!(s.ends_with("last error\nnew version\n"));assert_eq!(fs::read_to_string(dir.join("settings.json")).unwrap(),"preserve");
  fs::remove_dir_all(dir).unwrap();
 }
}
