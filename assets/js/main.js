(function(){
  const root = document.documentElement;
  const THEME_KEY = "a206918.theme";
  const SIDE_KEY = "a206918.sidebar";
  const CHECK_PREFIX = "a206918.chk.";

  function setTheme(theme){
    if(theme === "light"){ root.setAttribute("data-theme","light"); }
    else { root.removeAttribute("data-theme"); }
    localStorage.setItem(THEME_KEY, theme);
  }

  // Theme init
  const savedTheme = localStorage.getItem(THEME_KEY);
  if(savedTheme){ setTheme(savedTheme); }

  // Theme toggle
  const themeBtn = document.querySelector("[data-action='toggle-theme']");
  if(themeBtn){
    themeBtn.addEventListener("click", () => {
      const isLight = root.getAttribute("data-theme") === "light";
      setTheme(isLight ? "dark" : "light");
    });
  }

  // Mobile sidebar
  const sidebar = document.querySelector("#sidebar");
  const openBtn = document.querySelector("[data-action='open-menu']");
  const closeBtn = document.querySelector("[data-action='close-menu']");
  function openSidebar(){
    if(!sidebar) return;
    sidebar.style.display = "block";
    document.body.style.overflow = "hidden";
  }
  function closeSidebar(){
    if(!sidebar) return;
    sidebar.style.display = "none";
    document.body.style.overflow = "";
  }
  if(openBtn) openBtn.addEventListener("click", openSidebar);
  if(closeBtn) closeBtn.addEventListener("click", closeSidebar);
  if(sidebar){
    sidebar.addEventListener("click", (e) => {
      if(e.target === sidebar) closeSidebar();
    });
  }
  document.addEventListener("keydown", (e) => {
    if(e.key === "Escape") closeSidebar();
    // Ctrl/Cmd+K to focus search if present
    if((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k"){
      const s = document.querySelector("[data-role='search-input']");
      if(s){ e.preventDefault(); s.focus(); }
    }
  });

  // Checklist persistence
  document.querySelectorAll("input[type='checkbox'][data-check]").forEach((cb) => {
    const key = CHECK_PREFIX + cb.getAttribute("data-check");
    const saved = localStorage.getItem(key);
    if(saved === "1") cb.checked = true;
    cb.addEventListener("change", () => {
      localStorage.setItem(key, cb.checked ? "1" : "0");
    });
  });

  // Glossary search
  const glossaryInput = document.querySelector("[data-role='glossary-search']");
  const glossaryRows = Array.from(document.querySelectorAll("[data-role='glossary-row']"));
  if(glossaryInput && glossaryRows.length){
    const apply = () => {
      const q = glossaryInput.value.trim().toLowerCase();
      glossaryRows.forEach((row) => {
        const hay = (row.getAttribute("data-hay") || "").toLowerCase();
        row.style.display = hay.includes(q) ? "" : "none";
      });
    };
    glossaryInput.addEventListener("input", apply);
    apply();
  }
})();
