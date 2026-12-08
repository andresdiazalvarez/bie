const sessionKey = "bie-online-session";
let session;
let activeProject;
let baseline = [];
let onlineBusy = false;

function setOnlineStatus(message) {
  $("onlineStatus").textContent = message;
}

function storeSession(value) {
  session = value;
  if (value) sessionStorage.setItem(sessionKey, JSON.stringify(value));
  else sessionStorage.removeItem(sessionKey);
}

async function onlineRequest(path, { method = "GET", data, token } = {}) {
  const headers = { apikey: onlineConfig.publishableKey };
  if (token) headers.Authorization = `Bearer ${token}`;
  if (data !== undefined) headers["Content-Type"] = "application/json";
  if (method !== "GET") headers.Prefer = "return=representation";
  let response;
  try {
    response = await fetch(new URL(path, onlineConfig.url), {
      method, headers, body: JSON.stringify(data), signal: AbortSignal.timeout(60000),
    });
  } catch {
    throw new Error("No se pudo conectar. Comprueba la conexión e inténtalo de nuevo.");
  }
  if (!response.ok) {
    const error = new Error("El servidor rechazó la operación.");
    error.status = response.status;
    throw error;
  }
  return response.status === 204 ? null : response.json();
}

async function projectRequest(query, options = {}) {
  if (session.expires_at <= Date.now() / 1000 + 60) {
    try {
      storeSession(await onlineRequest("/auth/v1/token?grant_type=refresh_token", {
        method: "POST", data: { refresh_token: session.refresh_token },
      }));
    } catch (error) {
      if (error.status === 400 || error.status === 401) {
        showLogin();
        throw new Error("La sesión ha caducado. Vuelve a iniciar sesión.");
      }
      throw error;
    }
  }
  return onlineRequest(`/rest/v1/bie_projects?${query}`, { ...options, token: session.access_token });
}

async function onlineAction(action, { quiet = false } = {}) {
  if (onlineBusy) return;
  onlineBusy = true;
  $("projectWorkspace").inert = true;
  $("projectControls").inert = true;
  $("loginForm").inert = true;
  try {
    if (!quiet) setOnlineStatus("Procesando…");
    const message = await action();
    if (message) setOnlineStatus(message);
    else if (!quiet && $("onlineStatus").textContent === "Procesando…") setOnlineStatus("");
  } catch (error) {
    records = structuredClone(baseline);
    updateStats();
    if (!$("listView").classList.contains("hidden")) renderTable();
    setOnlineStatus(error.message);
    if (!quiet) alert(error.message);
    return false;
  } finally {
    onlineBusy = false;
    $("projectWorkspace").inert = false;
    $("projectControls").inert = false;
    $("loginForm").inert = false;
    $("projectSelect").value = activeProject?.id || "";
  }
  return true;
}

function showLogin() {
  storeSession(null);
  setProject(null);
  $("projectControls").classList.add("hidden");
  $("loginForm").classList.remove("hidden");
}

function setProject(project) {
  activeProject = project && { id: project.id, name: project.name, revision: project.revision };
  baseline = (project?.records || []).map(cleanRecord);
  records = structuredClone(baseline);
  $("projectWorkspace").classList.toggle("hidden", !project);
  $("projectNameForm").classList.toggle("hidden", !project);
  $("projectName").value = project?.name || "";
  clearFilters();
  updateStats();
  showView("home");
}

async function listProjects() {
  const projects = await projectRequest("select=id,name,revision&order=name.asc,id.asc");
  $("projectSelect").replaceChildren(new Option("Seleccionar proyecto", ""), ...projects.map(
    (project) => new Option(project.name, project.id)
  ));
  return projects;
}

async function readProject(id) {
  const [project] = await projectRequest(`id=eq.${encodeURIComponent(id)}&select=id,name,revision,records`);
  if (!project) throw new Error("El proyecto ya no está disponible.");
  return project;
}

function updateProjectSnapshot(project) {
  if ($("projectName").value === activeProject.name) $("projectName").value = project.name;
  activeProject = { id: project.id, name: project.name, revision: project.revision };
  baseline = project.records.map(cleanRecord);
  records = structuredClone(baseline);
  updateStats();
  if (!$("listView").classList.contains("hidden")) renderTable();
}

function applyRecordChanges(original, local, remote) {
  const originalById = new Map(original.map((record) => [record.id, record]));
  const localById = new Map(local.map((record) => [record.id, record]));
  const result = new Map(remote.map((record) => [record.id, record]));
  const same = (left, right) => JSON.stringify(left) === JSON.stringify(right);
  for (const id of new Set([...originalById.keys(), ...localById.keys()])) {
    const before = originalById.get(id);
    const after = localById.get(id);
    if (same(before, after)) continue;
    const current = result.get(id);
    if (same(current, after)) continue;
    if (!same(current, before)) {
      throw new Error("Esta ficha ha cambiado en otro dispositivo. Se ha conservado la versión guardada. Puedes volver al listado para revisarla.");
    }
    if (after) result.set(id, after);
    else result.delete(id);
  }
  return [...result.values()];
}

async function saveOnlineRecords(local) {
  const projectId = activeProject.id;
  const original = baseline;
  for (let attempt = 0; attempt < 4; attempt += 1) {
    const remote = await readProject(projectId);
    const next = applyRecordChanges(original, local, remote.records.map(cleanRecord));
    const [saved] = await projectRequest(
      `id=eq.${projectId}&revision=eq.${remote.revision}&select=id,name,revision,records`,
      { method: "PATCH", data: { records: next, revision: remote.revision + 1 } },
    );
    if (saved) {
      updateProjectSnapshot(saved);
      setOnlineStatus("Cambios guardados.");
      return records;
    }
  }
  throw new Error("El proyecto está recibiendo otros cambios. Intenta guardar de nuevo.");
}

function downloadOnlineProject() {
  return onlineAction(async () => {
    updateProjectSnapshot(await readProject(activeProject.id));
    await downloadExcel();
    return "Excel descargado.";
  });
}

async function refreshOnline() {
  if (!session || document.hidden || !$("formView").classList.contains("hidden")) return;
  await onlineAction(async () => {
    const projects = await listProjects();
    if (!activeProject) return;
    const current = projects.find((project) => project.id === activeProject.id);
    if (!current) {
      setProject(null);
      return "El proyecto se ha borrado en otro dispositivo.";
    }
    if (current.revision !== activeProject.revision) {
      updateProjectSnapshot(await readProject(current.id));
      return "Proyecto actualizado.";
    }
  }, { quiet: true });
}

function initOnline() {
  if (!/^https:\/\/[^/]+\.supabase\.co\/?$/.test(onlineConfig.url) ||
      !onlineConfig.publishableKey.startsWith("sb_publishable_")) {
    setOnlineStatus("BIE Online necesita la configuración de Supabase.");
    return;
  }
  fillYearLists();
  bindEvents();
  $("loginForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const credentials = Object.fromEntries(new FormData(event.currentTarget));
    onlineAction(async () => {
      let authenticated;
      try {
        authenticated = await onlineRequest("/auth/v1/token?grant_type=password", {
          method: "POST", data: credentials,
        });
      } catch (error) {
        if (error.status === 400 || error.status === 401) {
          throw new Error("Revisa el correo y la contraseña.");
        }
        throw error;
      }
      storeSession(authenticated);
      $("loginForm").reset();
      return showProjects();
    });
  });
  $("logout").addEventListener("click", () => onlineAction(async () => {
    if (canLeaveForm()) showLogin();
  }));
  $("projectSelect").addEventListener("change", (event) => onlineAction(async () => {
    const id = event.target.value;
    if (!canLeaveForm()) return;
    setProject(id ? await readProject(id) : null);
  }));
  $("createProject").addEventListener("click", () => onlineAction(async () => {
    if (!canLeaveForm()) return;
    const name = prompt("Nombre del proyecto")?.trim();
    if (!name) return;
    if (name.length > 120) throw new Error("Usa un nombre de hasta 120 caracteres.");
    const [project] = await projectRequest("select=id,name,revision,records", {
      method: "POST", data: { name },
    });
    setProject(project);
    await listProjects();
    return "Proyecto creado.";
  }));
  $("projectNameForm").addEventListener("submit", (event) => {
    event.preventDefault();
    onlineAction(async () => {
      const name = $("projectName").value.trim();
      if (!name) throw new Error("Escribe un nombre para el proyecto.");
      const [saved] = await projectRequest(
        `id=eq.${activeProject.id}&revision=eq.${activeProject.revision}&select=id,name,revision,records`,
        { method: "PATCH", data: { name, revision: activeProject.revision + 1 } },
      );
      if (!saved) throw new Error("El proyecto ha cambiado. Revisa la versión actual antes de renombrarlo.");
      activeProject.name = saved.name;
      activeProject.revision = saved.revision;
      $("projectName").value = saved.name;
      await listProjects();
      return "Nombre guardado.";
    });
  });
  $("deleteProject").addEventListener("click", () => onlineAction(async () => {
    if (!canLeaveForm()) return;
    if (!confirm(`¿Borrar «${activeProject.name}» y todas sus fichas y fotos?`)) return;
    const deleted = await projectRequest(
      `id=eq.${activeProject.id}&revision=eq.${activeProject.revision}&select=id`,
      { method: "DELETE" },
    );
    if (!deleted.length) throw new Error("El proyecto ha cambiado. Revisa la versión actual antes de borrarlo.");
    setProject(null);
    await listProjects();
    return "Proyecto borrado.";
  }));
  try { session = JSON.parse(sessionStorage.getItem(sessionKey)); } catch { storeSession(null); }
  $("loginForm").classList.remove("hidden");
  if (session) onlineAction(showProjects);
  setInterval(refreshOnline, 12000);
  document.addEventListener("visibilitychange", refreshOnline);
}

function canLeaveForm() {
  return $("formView").classList.contains("hidden") || confirm("¿Salir de la ficha sin guardar?");
}

function leaveForm(view) {
  if (!canLeaveForm()) return;
  showView(view);
  refreshOnline();
}

async function showProjects() {
  await listProjects();
  $("loginForm").classList.add("hidden");
  $("projectControls").classList.remove("hidden");
  return "Selecciona un proyecto.";
}

initOnline();
