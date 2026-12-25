
const rows=[...document.querySelectorAll('#matrix tbody tr')];
function filter(){const text=document.querySelector('#search').value.toLocaleLowerCase('vi').trim(),app=document.querySelector('#app').value,state=document.querySelector('#state').value;let count=0;for(const row of rows){const visible=(!app||row.dataset.app===app)&&(!state||row.dataset.state.split(' ').includes(state))&&(!text||row.dataset.search.includes(text));row.hidden=!visible;if(visible)count++}document.querySelector('#count').textContent=count+' / '+rows.length+' câu'}
for(const id of ['search','app','state'])document.getElementById(id).addEventListener('input',filter);
window.addEventListener('hashchange',()=>{const target=document.getElementById(decodeURIComponent(location.hash.slice(1)));if(target&&target.tagName==='TR'){document.querySelector('#search').value='';document.querySelector('#app').value='';document.querySelector('#state').value='';filter();target.scrollIntoView({block:'center'});}});
