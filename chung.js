/* Link Apps Script (đuôi /exec) */
var API="https://script.google.com/macros/s/AKfycbwcz9p2EjPCJZ1z4KxSSU1Wk0ExFlpSJ_DYImm5D_Y9s_uTlHt_P7JdFjN-Z0PhJ5WNhA/exec";
function $(id){return document.getElementById(id)}
function tao(tag,lop,chu){var e=document.createElement(tag);if(lop)e.className=lop;if(chu!=null)e.textContent=chu;return e}
/* Gọi Apps Script, tự thử lại khi nhiều người vào cùng lúc */
function goi(ham,ds,lan){
  lan=lan==null?5:lan;
  var ct=window.AbortController?new AbortController():null,hen=ct&&setTimeout(function(){ct.abort()},30000);
  return fetch(API,{method:'POST',credentials:'omit',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({ham:ham,ds:ds||[]}),signal:ct?ct.signal:undefined})
    .then(function(r){return r.json()}).then(function(r){
      clearTimeout(hen);
      if(r.loi){var e=new Error(r.loi);e.dung=/Sai mã/.test(r.loi);throw e}
      return r.kq;
    }).catch(function(e){
      clearTimeout(hen);
      if(lan<=0||e.dung)throw e;
      return new Promise(function(x){setTimeout(x,800+Math.random()*2500)}).then(function(){return goi(ham,ds,lan-1)});
    });
}
/* Mã ban tổ chức nằm sau dấu # nên không gửi lên máy chủ web */
function maBTC(){return decodeURIComponent((location.hash.match(/k=([^&]+)/)||[])[1]||'')}
function linkBau(){return new URL('./',location.href.split(/[?#]/)[0]).href}
/* Ảnh: thử 2 đường của Google, không được thì lấy qua máy chủ */
function ganAnh(img,id,rong){
  var ds=['https://lh3.googleusercontent.com/d/'+id+'=w'+rong,'https://drive.google.com/thumbnail?id='+id+'&sz=w'+rong],i=0;
  img.referrerPolicy='no-referrer';img._id=id;
  img.onerror=function(){
    i++;
    if(i<ds.length){img.src=ds[i];return}
    img.onerror=null;
    goi('anhDuPhong',[id],2).then(function(s){if(s&&img._id===id)img.src=s},function(){});
  };
  img.src=ds[0];
}
function tenAnh(a){return a.ten||('Nụ cười số '+a.so)}
