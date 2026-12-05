/* Bassett public site. SITE_EMAIL: the inbox the site shows for contact & job inquiries.
   Leave it blank and the email lines stay hidden; fill it in and they appear on every page. */
var SITE_EMAIL = "";
(function(){
  var m=document.getElementById("menu"), n=document.getElementById("nav");
  if(m&&n) m.onclick=function(){ var o=n.classList.toggle("open"); m.setAttribute("aria-expanded",o?"true":"false"); };
  var y=document.getElementById("yr"); if(y) y.textContent=new Date().getFullYear();
  if(SITE_EMAIL){
    document.querySelectorAll(".email-link").forEach(function(a){ a.href="mailto:"+SITE_EMAIL; a.textContent=SITE_EMAIL; });
    document.querySelectorAll(".email-only").forEach(function(e){ e.classList.remove("hide"); });
    document.querySelectorAll(".email-line").forEach(function(e){ e.innerHTML=' &middot; <a href="mailto:'+SITE_EMAIL+'">'+SITE_EMAIL+'</a>'; });
  }
})();
