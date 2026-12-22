function sheet(n){var s=SpreadsheetApp.getActive();return s.getSheetByName(n)||s.insertSheet(n)}
function rows(n){var s=sheet(n);return s.getLastRow()?s.getDataRange().getValues():[]}
function clean(v,max){v=String(v||'').trim().slice(0,max);return /^[=+\-@]/.test(v)?' '+v:v}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function posts(){return rows('posts').map(function(r){return{at:r[0],title:r[1],body:r[2],imgs:r[3]?String(r[3]).split(','):[]}}).reverse()}
function doGet(){return out({ok:true,posts:posts()})}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    var q=JSON.parse(e.postData.contents),cache=CacheService.getScriptCache();
    if(q.action==='comment'){
      var n=clean(q.name,60),t=clean(q.text,800);if(!n||!t)return out({error:'નામ અને કોમેન્ટ લખો.'});
      sheet('comments').appendRow([Date.now(),n,t]);return out({ok:true});
    }
    var fails=Number(cache.get('fails')||0);
    if(fails>=5)return out({error:'ઘણા ખોટા પ્રયત્ન. 15 મિનિટ પછી પ્રયત્ન કરો.'});
    var pw='8511484582';
    if(!pw||q.password!==pw){cache.put('fails',String(fails+1),900);return out({error:'ખોટો પાસવર્ડ.'})}
    if(q.action==='delete'){
      var name=q.kind==='posts'?'posts':'comments';
      var i=rows(name).map(function(r){return r[0]}).indexOf(q.at);
      if(i>-1)sheet(name).deleteRow(i+1);
    }
    if(q.action==='post'){
      var ids=(q.photos||[]).map(function(b,k){
        var f=DriveApp.createFile(Utilities.newBlob(Utilities.base64Decode(b),'image/jpeg','post-'+Date.now()+'-'+k+'.jpg'));
        f.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);return f.getId();
      });
      sheet('posts').appendRow([Date.now(),clean(q.title,120),clean(q.body,2000),ids.join(',')]);
    }
    return out({ok:true,posts:posts(),comments:rows('comments').map(function(r){return{at:r[0],name:r[1],text:r[2]}}).reverse()});
  }catch(err){return out({error:'સર્વરમાં ભૂલ: '+err.message})}
  finally{lock.releaseLock()}
}
