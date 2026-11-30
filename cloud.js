"use strict";
const Cloud = (() => {
  const root = "https://graph.microsoft.com/v1.0";
  const redirectUri = "https://torwoe.github.io/dayplanning/";
  const scopes = ["User.Read", "Files.ReadWrite"];
  const people = ["Torsten", "Marlene"];
  const auth = new msal.PublicClientApplication({auth:{clientId:"e3fb63c8-7a06-413a-8d02-82f467b27abc",authority:"https://login.microsoftonline.com/consumers",redirectUri},cache:{cacheLocation:"sessionStorage"}});
  let account, user, folder, profiles = {}, cache = new Map();
  function fail(message, status) { return Object.assign(new Error(message), {status}); }
  function check(response) {
    if (response.ok) return response;
    const msg = {403:"Dein Konto hat keinen Zugriff auf diesen Ordner.",404:"Datei oder Ordner wurde nicht gefunden.",409:"Gleichzeitige Änderung. Bitte aktualisieren und erneut öffnen.",412:"Der Eintrag wurde inzwischen geändert. Bitte erneut öffnen.",429:"OneDrive ist ausgelastet. Bitte später erneut versuchen."};
    throw fail(msg[response.status] || "OneDrive-Anfrage fehlgeschlagen (" + response.status + ").", response.status);
  }
  async function graph(path, options = {}) {
    const url = path.startsWith("/") ? root + path : path;
    if (!url.startsWith(root + "/")) throw Error("Ungültige Graph-Adresse.");
    const token = await auth.acquireTokenSilent({account,scopes});
    const response = check(await fetch(url,{...options,cache:"no-store",headers:{Authorization:"Bearer " + token.accessToken,...options.headers}}));
    return response.status === 204 ? null : response.json();
  }
  function drivePath(item) { return "/drives/" + encodeURIComponent(folder.drive) + "/items/" + encodeURIComponent(item); }
  const base = () => drivePath(folder.id);
  function locate(item) {
    const target = item.remoteItem || item;
    if (!target.folder || !target.parentReference?.driveId || !target.id) throw Error("Bitte einen OneDrive-Ordner auswählen.");
    return {drive:target.parentReference.driveId,id:target.id,name:target.name};
  }
  async function jsonFile(item) {
    let url = item["@microsoft.graph.downloadUrl"];
    if (!url) url = (await graph(drivePath(item.id)))["@microsoft.graph.downloadUrl"];
    return check(await fetch(url,{cache:"no-store",credentials:"omit",referrerPolicy:"no-referrer"})).json();
  }
  async function newFile(name, value) {
    const session = await graph(base() + ":/" + encodeURIComponent(name) + ":/createUploadSession",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({item:{"@microsoft.graph.conflictBehavior":"fail",name}})});
    return sendBytes(session.uploadUrl,value);
  }
  async function sendBytes(url,value) {
    const bytes = new TextEncoder().encode(JSON.stringify(value,null,2));
    return check(await fetch(url,{method:"PUT",headers:{"Content-Range":"bytes 0-" + (bytes.length-1) + "/" + bytes.length},body:bytes})).json();
  }
  async function list() {
    let next = base() + "/children";
    const entries = [], bindings = {}, fresh = new Map();
    while (next) {
      const page = await graph(next);
      for (const item of page.value) {
        const profile = /^dayplanning-profil-(Torsten|Marlene)\.json$/.exec(item.name);
        if (!item.file || (!profile && !/^dayplanning-eintrag-[0-9a-f-]{36}\.json$/.test(item.name))) continue;
        const previous = cache.get(item.id);
        const data = previous && previous.etag === item.eTag ? previous.data : await jsonFile(item);
        fresh.set(item.id,{data,etag:item.eTag});
        if (profile) bindings[profile[1]] = data.user;
        else if (people.includes(data.person) && Number.isInteger(data.category) && data.category >= 0 && data.category < 3 && typeof data.date === "string" && /^\d\d:\d\d$/.test(data.from) && /^\d\d:\d\d$/.test(data.until)) entries.push({...data,file:item.id,etag:item.eTag});
      }
      next = page["@odata.nextLink"];
    }
    profiles = bindings;
    cache = fresh;
    return entries.filter(entry=>profiles[entry.person] === entry.user);
  }
  // A short exclusive OneDrive folder also serializes edits begun at the same instant.
  async function exclusive(name, fn) {
    const lock = await graph(base()+"/children",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name,folder:{},"@microsoft.graph.conflictBehavior":"fail"})});
    try {return await fn();} finally {await graph(drivePath(lock.id),{method:"DELETE"});}
  }
  const person = () => people.find(p => profiles[p] === user?.id);
  async function bind(p) {
    if (!people.includes(p)) throw Error("Unbekanntes Profil.");
    await exclusive("dayplanning-profilsperre",async()=>{
      await list();
      if (person() || profiles[p]) throw Error("Die Zuordnung wurde bereits vorgenommen. Bitte aktualisieren.");
      await newFile("dayplanning-profil-" + p + ".json",{user:user.id});
      profiles[p] = user.id;
    });
  }
  async function change(data,original,remove=false) {
    if (!person() || person() !== data.person || (original && (original.user !== user.id || original.person !== person()))) throw Error("Nur eigene Einträge können geändert werden.");
    const value = {...data,user:user.id};
    if (!original) return newFile("dayplanning-eintrag-" + value.id + ".json",value);
    if (!original.etag) throw Error("Dateiversion fehlt. Bitte neu laden.");
    return exclusive("dayplanning-sperre-" + original.id,async()=>{
      const path = drivePath(original.file);
      const headers = {"If-Match":original.etag};
      if (remove) return graph(path,{method:"DELETE",headers});
      const session = await graph(path+"/createUploadSession",{method:"POST",headers:{...headers,"Content-Type":"application/json"},body:"{}"});
      return sendBytes(session.uploadUrl,value);
    });
  }
  async function init() {
    const result = await auth.handleRedirectPromise();
    account = result?.account || auth.getActiveAccount() || auth.getAllAccounts()[0];
    if (!account) return;
    auth.setActiveAccount(account);
    user = await graph("/me?$select=id,displayName");
    const saved = localStorage.getItem("dayplanning.folder." + user.id);
    if (saved) folder = JSON.parse(saved);
    else {
      try {folder = locate(await graph("/me/drive/root:/MuT/dayplanning"));} catch(e) {if (e.status !== 404) throw e;}
    }
  }
  async function shared(link) {
    const url = new URL(link);
    if (url.protocol !== "https:") throw Error("Bitte einen HTTPS-Freigabelink eingeben.");
    const encoded = btoa(Array.from(new TextEncoder().encode(url.href),c=>String.fromCharCode(c)).join("")).replace(/=+$/,"").replace(/\+/g,"-").replace(/\//g,"_");
    let target = locate(await graph("/shares/u!" + encoded + "/driveItem",{headers:{Prefer:"redeemSharingLinkIfNecessary"}}));
    if (target.name.toLowerCase() === "mut") target = locate(await graph("/drives/"+encodeURIComponent(target.drive)+"/items/"+encodeURIComponent(target.id)+":/dayplanning"));
    if (target.name.toLowerCase() !== "dayplanning") throw Error("Bitte den Ordner MuT oder dayplanning freigeben.");
    folder = target; cache.clear(); profiles = {};
    localStorage.setItem("dayplanning.folder." + user.id,JSON.stringify(folder));
  }
  return {init,list,bind,change,shared,person,people,get user(){return user;},get folder(){return folder;},get profiles(){return profiles;},get account(){return account;},
    login:()=>auth.loginRedirect({scopes,prompt:"select_account",redirectUri}),logout:()=>auth.logoutRedirect({account,postLogoutRedirectUri:redirectUri})};
})();
