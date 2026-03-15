// ================================================================
// VECTOR CLASSES — Auth.gs  v2.0
// ================================================================

function getUsers_() {
  var raw = PropertiesService.getScriptProperties().getProperty('VC_USERS');
  if (!raw) return getDefaultUsers_();
  return JSON.parse(raw);
}
function getDefaultUsers_() {
  return [
    {username:'admin',   password:'vc@admin2026', role:'admin',      name:'Admin',             subject:null},
    {username:'mgmt1',   password:'mgmt@2026',    role:'management', name:'Management',        subject:null},
    {username:'physics', password:'phy@teach',    role:'teacher',    name:'Physics Teacher',   subject:'Physics'},
    {username:'chem',    password:'chem@teach',   role:'teacher',    name:'Chemistry Teacher', subject:'Chemistry'},
    {username:'bio',     password:'bio@teach',    role:'teacher',    name:'Biology Teacher',   subject:'Biology'},
    {username:'math',    password:'math@teach',   role:'teacher',    name:'Math Teacher',      subject:'Math'},
    {username:'english', password:'eng@teach',    role:'teacher',    name:'English Teacher',   subject:'English'}
  ];
}
function login(username, password) {
  var users = getUsers_();
  var user  = users.find(function(u){return u.username===username&&u.password===password;});
  if (!user) return {success:false, message:'ভুল ইউজারনেম বা পাসওয়ার্ড।'};
  var token   = Utilities.getUuid();
  CacheService.getScriptCache().put('VC_SESS_'+token,
    JSON.stringify({username:user.username,role:user.role,name:user.name,subject:user.subject||null}), 21600);
  return {success:true, token:token,
    user:{username:user.username,role:user.role,name:user.name,subject:user.subject||null}};
}
function validateSession(token) {
  if (!token) return null;
  var raw = CacheService.getScriptCache().get('VC_SESS_'+token);
  return raw ? JSON.parse(raw) : null;
}
function logout(token) {
  if (token) CacheService.getScriptCache().remove('VC_SESS_'+token);
  return true;
}
// Run once from editor to set passwords
function setupUsers() {
  var users = [
    {username:'admin',   password:'CHANGE_ME', role:'admin',      name:'Vector Admin',       subject:null},
    {username:'mgmt1',   password:'CHANGE_ME', role:'management', name:'Management',         subject:null},
    {username:'physics', password:'CHANGE_ME', role:'teacher',    name:'Physics Teacher',    subject:'Physics'},
    {username:'chem',    password:'CHANGE_ME', role:'teacher',    name:'Chemistry Teacher',  subject:'Chemistry'},
    {username:'bio',     password:'CHANGE_ME', role:'teacher',    name:'Biology Teacher',    subject:'Biology'},
    {username:'math',    password:'CHANGE_ME', role:'teacher',    name:'Math Teacher',       subject:'Math'},
    {username:'english', password:'CHANGE_ME', role:'teacher',    name:'English Teacher',    subject:'English'}
  ];
  PropertiesService.getScriptProperties().setProperty('VC_USERS', JSON.stringify(users));
  Logger.log('Users saved.');
}
