const {app,BrowserWindow,session,desktopCapturer,systemPreferences,shell}=require('electron');
const path=require('path');

function createWindow(){
  const win=new BrowserWindow({width:1100,height:780,backgroundColor:'#0f1115',title:'실시간 동시통역',
    webPreferences:{contextIsolation:true,nodeIntegration:false,backgroundThrottling:false}});
  win.loadFile(path.join(__dirname,'web','index.html'));
  win.webContents.setWindowOpenHandler(({url})=>{shell.openExternal(url);return{action:'deny'}});
}

app.whenReady().then(async()=>{
  // 마이크/오디오 권한은 이 앱 자체 화면에만 허용
  session.defaultSession.setPermissionRequestHandler((wc,perm,cb)=>cb(['media','display-capture'].includes(perm)));
  // 웹앱이 getDisplayMedia를 부르면 화면 선택창 없이 "컴퓨터 전체 소리(loopback)"를 돌려줌
  session.defaultSession.setDisplayMediaRequestHandler(async(req,cb)=>{
    try{
      const sources=await desktopCapturer.getSources({types:['screen']});
      cb({video:sources[0],audio:'loopback'});
    }catch(e){console.error(e);cb({})}
  });
  if(process.platform==='darwin'){try{await systemPreferences.askForMediaAccess('microphone')}catch(e){}}
  createWindow();
  app.on('activate',()=>{if(!BrowserWindow.getAllWindows().length)createWindow()});
});
app.on('window-all-closed',()=>{if(process.platform!=='darwin')app.quit()});
