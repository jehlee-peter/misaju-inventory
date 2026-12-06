// 웹앱(../index.html)을 앱 안으로 복사
const fs=require('fs'),path=require('path');
fs.mkdirSync(path.join(__dirname,'web'),{recursive:true});
fs.copyFileSync(path.join(__dirname,'..','index.html'),path.join(__dirname,'web','index.html'));
console.log('web/index.html 복사 완료');
