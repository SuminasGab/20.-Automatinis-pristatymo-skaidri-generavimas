'use strict';
let lang=localStorage.getItem('sfLocale')==='en'?'en':'lt';
let mode=localStorage.getItem('sfMode')==='dark'?'dark':'light';
function render(){document.documentElement.lang=lang;document.documentElement.dataset.mode=mode;document.getElementById('lt').hidden=lang!=='lt';document.getElementById('en').hidden=lang!=='en';document.getElementById('language').textContent=lang==='lt'?'EN':'LT';document.getElementById('theme').textContent=mode==='dark'?'☀':'☾';}
document.getElementById('language').onclick=()=>{lang=lang==='lt'?'en':'lt';localStorage.setItem('sfLocale',lang);render();};
document.getElementById('theme').onclick=()=>{mode=mode==='dark'?'light':'dark';localStorage.setItem('sfMode',mode);render();};render();
