"use strict";
const Cloud = (() => {
  const root = "https://graph.microsoft.com/v1.0";
  const redirectUri = "https://torwoe.github.io/dayplanning/";
  const scopes = ["User.Read", "Files.ReadWrite"];
  const people = ["Torsten", "Marlene"];
  const auth = new msal.PublicClientApplication({auth:{clientId:"e3fb63c8-7a06-413a-8d02-82f467b27abc",authority:"https://login.microsoftonline.com/consumers",redirectUri},cache:{cacheLocation:"localStorage"}});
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
  const calendarName = owner => "dayplanning-termine-" + owner + ".json";

  async function readFolder() {
    let next = base() + "/children";
    const calendars = new Map(), legacy = [], bindings = {}, fresh = new Map();
    while (next) {
      const page = await graph(next);
      for (const item of page.value) {
        const profile = /^dayplanning-profil-(Torsten|Marlene)\.json$/.exec(item.name);
        const owner = people.find(name => calendarName(name) === item.name);
        const old = /^dayplanning-eintrag-([0-9a-f-]{36})\.json$/.exec(item.name);
        if (!item.file || (!profile && !owner && !old)) continue;
        const previous = cache.get(item.id);
        const data = previous && previous.etag === item.eTag ? previous.data : await jsonFile(item);
        fresh.set(item.id,{data,etag:item.eTag});
        if (profile) bindings[profile[1]] = data.user;
        else if (owner) {
          if (data.person !== owner || !Array.isArray(data.entries) ||
              data.entries.some(entry => !entry.id || entry.person !== owner || entry.user !== data.user) ||
              new Set(data.entries.map(entry => entry.id)).size !== data.entries.length)
            throw Error("Ungültige Termindatei für " + owner);
          calendars.set(owner,{item,data});
        } else if (data.id === old[1] && people.includes(data.person) && data.user)
          legacy.push({item,data});
      }
      next = page["@odata.nextLink"];
    }
    profiles = bindings;
    cache = fresh;
    return {calendars,legacy};
  }

  async function saveCalendar(calendar, data) {
    if (!calendar) return newFile(calendarName(data.person),data);
    const session = await graph(drivePath(calendar.item.id) + "/createUploadSession",{
      method:"POST", headers:{"If-Match":calendar.item.eTag,"Content-Type":"application/json"},body:"{}"
    });
    return sendBytes(session.uploadUrl,data);
  }

  async function migrate(owner, state) {
    const calendar = state.calendars.get(owner);
    if (profiles[owner] !== user.id || (calendar && calendar.data.user !== user.id))
      throw Error("Kontozuordnung prüfen.");
    const entries = new Map((calendar?.data.entries || []).map(entry => [entry.id,entry]));
    const old = state.legacy.filter(({data}) => data.person === owner && data.user === user.id);
    let changed = !calendar;
    for (const {data} of old) {
      const existing = entries.get(data.id);
      if (existing && JSON.stringify(existing) !== JSON.stringify(data))
        throw Error("Ein alter Termin wurde parallel geändert. Beide Fassungen sind erhalten.");
      if (!existing) { entries.set(data.id,data); changed = true; }
    }
    if (changed) await saveCalendar(calendar,{person:owner,user:user.id,entries:[...entries.values()]});
    // Only remove the exact legacy version already committed to the calendar.
    for (const {item} of old)
      await graph(drivePath(item.id),{method:"DELETE",headers:{"If-Match":item.eTag}});
  }

  async function list() {
    let state = await readFolder();
    const owner = person();
    if (owner && (!state.calendars.has(owner) ||
        state.legacy.some(({data}) => data.person === owner && data.user === user.id))) {
      await exclusive("dayplanning-kalendersperre-" + owner,async()=>migrate(owner,await readFolder()));
      state = await readFolder();
    }
    const entries = new Map();
    for (const {data} of state.legacy)
      if (profiles[data.person] === data.user) entries.set(data.person + data.id,data);
    for (const [name,{data}] of state.calendars)
      if (profiles[name] === data.user)
        for (const entry of data.entries) entries.set(name + entry.id,entry);
    return [...entries.values()];
  }
  // A short exclusive OneDrive folder also serializes edits begun at the same instant.
  async function exclusive(name, fn) {
    const lock = await graph(base()+"/children",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name,folder:{},"@microsoft.graph.conflictBehavior":"fail"})});
    try {return await fn();} finally {await graph(drivePath(lock.id),{method:"DELETE"});}
  }
  const person = () => user?.id ? people.find(p => profiles[p] === user.id) : undefined;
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
    const owner = data.person;
    return exclusive("dayplanning-kalendersperre-" + owner,async()=>{
      let state = await readFolder();
      if (!state.calendars.has(owner) || state.legacy.some(({data}) => data.person === owner && data.user === user.id)) {
        await migrate(owner,state);
        state = await readFolder();
      }
      const calendar = state.calendars.get(owner);
      if (person() !== owner || calendar?.data.user !== user.id) throw Error("Kontozuordnung prüfen.");
      const entries = [...calendar.data.entries];
      const index = entries.findIndex(entry => entry.id === data.id);
      if (original ? JSON.stringify(entries[index]) !== JSON.stringify(original) : index !== -1)
        throw fail("Dieser Termin wurde inzwischen geändert. Bitte erneut öffnen.",412);
      const value = {...data,user:user.id};
      if (remove) entries.splice(index,1);
      else if (original) entries[index] = value;
      else entries.push(value);
      await saveCalendar(calendar,{...calendar.data,entries});
    });
  }
  async function init() {
    const result = await auth.handleRedirectPromise();
    account = result?.account || auth.getActiveAccount();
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
