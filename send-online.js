(() => {
  const url = "https://gamxlfiebpthhjjyflxy.supabase.co";
  const publicKey = "sb_publishable_BIomQO77cVQfLg97MnKrJA_0_FB8dB2";
  const dialog = $("sendOnlineDialog");
  const login = $("sendOnlineLogin");
  const destination = $("sendOnlineDestination");
  const select = $("sendOnlineProject");
  const nameInput = $("sendOnlineName");
  const status = $("sendOnlineStatus");
  let token = "";
  let busy = false;
  let receiving = false;

  async function request(path, { method = "GET", data, headers = {} } = {}) {
    let response;
    try {
      response = await fetch(url + path, {
        method,
        headers: {
          apikey: publicKey,
          ...(token ? { Authorization: `Bearer ${token}` } : {}),
          ...(data ? { "Content-Type": "application/json", Prefer: "return=representation" } : {}),
          ...headers,
        },
        body: JSON.stringify(data),
        signal: AbortSignal.timeout(60000),
      });
    } catch {
      throw new Error("No se pudo conectar. Comprueba internet y vuelve a intentarlo.");
    }
    if (!response.ok) {
      if (response.status === 401 && token) {
        showLogin();
        throw new Error("La sesión ha caducado. Vuelve a iniciar sesión.");
      }
      if (path.startsWith("/auth/") && response.status === 400) {
        throw new Error("Comprueba el correo y la contraseña de BIE Online.");
      }
      if (response.status === 413) throw new Error("El proyecto supera el tamaño admitido por el servidor.");
      throw new Error(`BIE Online no pudo completar la operación (HTTP ${response.status}).`);
    }
    return response.json();
  }

  const projectsPath = "/rest/v1/bie_projects";

  async function run(task) {
    if (busy) return;
    busy = true;
    dialog.setAttribute("aria-busy", "true");
    login.inert = true;
    destination.inert = true;
    $("sendOnlineClose").disabled = true;
    try {
      await task();
    } catch (error) {
      status.textContent = error.message;
    } finally {
      busy = false;
      dialog.removeAttribute("aria-busy");
      login.inert = false;
      destination.inert = false;
      $("sendOnlineClose").disabled = false;
    }
  }

  function showLogin() {
    token = "";
    login.reset();
    login.classList.remove("hidden");
    destination.classList.add("hidden");
  }

  function updateNameField() {
    const creating = select.value === "new";
    $("sendOnlineNameLabel").classList.toggle("hidden", !creating);
    nameInput.disabled = !creating;
    nameInput.required = creating;
  }

  function indexSyco(items) {
    const index = new Map();
    for (const record of items) {
      const key = sycoKey(record.cantidad);
      if (key) index.set(key, index.has(key) ? null : record);
    }
    return index;
  }

  function mergeTransfer(remote, local) {
    const next = remote.map(cleanRecord);
    const byId = new Map(next.map((record) => [record.id, record]));
    const localIds = new Set(local.map((record) => record.id));
    const remoteSyco = indexSyco(next);
    const localSyco = indexSyco(local);
    let added = 0;
    let combined = 0;
    for (const record of local) {
      const key = sycoKey(record.cantidad);
      const match = remoteSyco.get(key);
      const target = byId.get(record.id) ||
        (localSyco.get(key) && match && !localIds.has(match.id) ? match : null);
      if (!target) {
        next.push(record);
        added += 1;
      } else if (mergeRecordWithoutOverwriting(target, record)) {
        combined += 1;
      }
    }
    return { next, added, combined };
  }

  async function sendRecords(projectId, snapshot) {
    const filter = `id=eq.${encodeURIComponent(projectId)}`;
    for (let attempt = 0; attempt < 4; attempt += 1) {
      const [project] = await request(`${projectsPath}?${filter}&select=records,revision`);
      if (!project) throw new Error("El proyecto seleccionado ya no está disponible.");
      const result = mergeTransfer(project.records, snapshot);
      if (!result.added && !result.combined) return result;
      const saved = await request(`${projectsPath}?${filter}&revision=eq.${project.revision}&select=id`, {
        method: "PATCH",
        data: { records: result.next, revision: project.revision + 1 },
      });
      if (saved.length) return result;
    }
    throw new Error("El proyecto está recibiendo otros cambios. Vuelve a intentar el envío.");
  }

  async function receiveRecords(projectId, name) {
    status.textContent = "Leyendo fichas y fotos…";
    const filter = `id=eq.${encodeURIComponent(projectId)}`;
    const [project] = await request(`${projectsPath}?${filter}&select=records`);
    if (!project) throw new Error("El proyecto seleccionado ya no está disponible.");
    if (!project.records.length) {
      status.textContent = "El proyecto todavía no tiene fichas.";
      return;
    }
    const overwrite = $("receiveOnlineMode").value === "update";
    const action = overwrite
      ? "Los campos de las fichas coincidentes tomarán los valores de BIE Online."
      : "Se conservarán los campos que ya estén rellenados en el móvil.";
    if (!confirm(`¿Traer ${project.records.length} fichas y sus fotos de «${name}»? ${action}`)) {
      status.textContent = "Descarga cancelada.";
      return;
    }
    const next = records.map(cleanRecord);
    const byId = new Map(next.map((record) => [record.id, record]));
    let added = 0;
    let combined = 0;
    for (const incoming of project.records.map(cleanRecord)) {
      const current = byId.get(incoming.id);
      if (!current) {
        next.push(incoming);
        byId.set(incoming.id, incoming);
        added += 1;
        continue;
      }
      let changed = mergeRecordWithoutOverwriting(current, incoming);
      if (overwrite) {
        for (const field of fields) {
          if (field !== "observaciones" && current[field] !== incoming[field]) {
            current[field] = incoming[field];
            changed = true;
          }
        }
      }
      if (changed) combined += 1;
    }
    if (added || combined) {
      await writeState(next);
      records = next;
      updateStats();
    }
    status.textContent = `«${name}» guardado en el móvil. Añadidas: ${added}. Combinadas: ${combined}. Sin cambios: ${project.records.length - added - combined}.`;
  }

  function openTransfer(receive) {
    if (!receive && !records.length) return alert("No hay fichas para enviar.");
    receiving = receive;
    showLogin();
    nameInput.value = "";
    $("receiveOnlineMode").value = "fill";
    $("receiveOnlineModeLabel").classList.toggle("hidden", !receive);
    $("sendOnlineTitle").textContent = receive ? "Traer de BIE Online" : "Enviar a BIE Online";
    $("sendOnlineProjectLabel").textContent = receive ? "Proyecto de origen" : "Proyecto de destino";
    $("sendOnlineSubmit").textContent = receive ? "Traer fichas y fotos" : "Enviar fichas y fotos";
    status.textContent = receive
      ? "Entra con tu cuenta de BIE Online."
      : `${records.length} fichas con sus fotos listas para enviar.`;
    dialog.showModal();
  }
  $("sendOnlineBtn").addEventListener("click", () => openTransfer(false));
  $("receiveOnlineBtn").addEventListener("click", () => openTransfer(true));
  $("sendOnlineClose").addEventListener("click", () => dialog.close());
  dialog.addEventListener("cancel", (event) => {
    if (busy) event.preventDefault();
  });
  dialog.addEventListener("close", showLogin);
  select.addEventListener("change", updateNameField);

  login.addEventListener("submit", (event) => {
    event.preventDefault();
    const credentials = Object.fromEntries(new FormData(login));
    run(async () => {
      status.textContent = "Conectando con BIE Online…";
      const session = await request("/auth/v1/token?grant_type=password", {
        method: "POST", data: credentials,
      });
      token = session.access_token;
      login.reset();
      const options = [new Option("Selecciona un proyecto", "")];
      if (!receiving) options.push(new Option("Crear proyecto nuevo", "new"));
      for (let offset = 0; ; offset += 100) {
        const page = await request(`${projectsPath}?select=id,name&order=name.asc,id.asc&limit=100&offset=${offset}`);
        options.push(...page.map((project) => new Option(project.name, project.id)));
        if (page.length < 100) break;
      }
      select.replaceChildren(...options);
      updateNameField();
      login.classList.add("hidden");
      destination.classList.remove("hidden");
      status.textContent = receiving
        ? (options.length > 1 ? "Elige el proyecto que quieres traer al móvil." : "Todavía no tienes proyectos en BIE Online.")
        : "Elige el proyecto al que quieres enviar las fichas.";
    });
  });

  destination.addEventListener("submit", (event) => {
    event.preventDefault();
    run(async () => {
      const creating = select.value === "new";
      const name = creating ? nameInput.value.trim() : select.selectedOptions[0]?.text;
      if (!name || !select.value) throw new Error("Selecciona un proyecto o escribe un nombre.");
      if (receiving) return receiveRecords(select.value, name);
      const snapshot = records.map(cleanRecord);
      if (!snapshot.length) throw new Error("No hay fichas para enviar.");
      if (!confirm(`¿Enviar ${snapshot.length} fichas y sus fotos a «${name}»?`)) return;
      status.textContent = "Enviando fichas y fotos…";
      if (creating) {
        const [project] = await request(`${projectsPath}?select=id,name`, {
          method: "POST", data: { name },
        });
        select.add(new Option(project.name, project.id));
        select.value = project.id;
        updateNameField();
      }
      const { added, combined } = await sendRecords(select.value, snapshot);
      status.textContent = `Envío a «${name}» completado. Añadidas: ${added}. Combinadas: ${combined}. Sin cambios: ${snapshot.length - added - combined}.`;
    });
  });
})();
