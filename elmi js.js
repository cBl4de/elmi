// --- Seminar Data Structure Example --- //
const DEFAULT_SEMINARS = [
  {
    id: 1,
    category: 'Πρώτες Βοήθειες',
    title: 'Πρώτες Βοήθειες στην Εργασία',
    description: 'Εκπαίδευση σε πρώτες βοήθειες για επαγγελματικούς χώρους με πρακτική εξάσκηση.',
    duration: '18 ώρες',
    dates: ['15/12, 07:00 π.μ.', '29/12, 14:00 μ.μ.', '13/1, 09:00 π.μ.'],
    objectives: ['Καρδιοαναπνευστική αναζωογόνηση', 'Αιμορραγίες', 'Εγκαύματα'],
    prerequisites: ''
  },
  // ... add more sample seminars if desired ...
];

let seminars = JSON.parse(localStorage.getItem('seminars')) || DEFAULT_SEMINARS;

// --- Helpers: Show/Hide Sections --- //
function showSection(id) {
  document.querySelectorAll('section').forEach(s => s.style.display = 'none');
  if (document.getElementById(id)) document.getElementById(id).style.display = '';
}

document.querySelectorAll('.nav__link').forEach(link => {
  link.onclick = e => {
    e.preventDefault();
    showSection(link.getAttribute('href').substring(1));
  };
});

// --- Render Categories --- //
function renderCategories() {
  const cats = [
    {icon:'🚑', name:'Πρώτες Βοήθειες', desc:'Εκπαίδευση για επείγοντα περιστατικά'},
    {icon:'💼', name:'Επαγγελματική Εκπαίδευση', desc:'Εξειδικευμένα επαγγελματικά σεμινάρια'},
    {icon:'📊', name:'Μεθοδολογία & Αποτελέσματα', desc:'Πρακτικές και διαδραστικές μέθοδοι'}
  ];
  const grid = document.getElementById('categoriesGrid');
  grid.innerHTML = '';
  cats.forEach(cat => {
    const card = document.createElement('div');
    card.className = 'category-card';
    card.innerHTML = `<div class="category-card__icon">${cat.icon}</div>
      <h3 class="category-card__title">${cat.name}</h3>
      <div class="category-card__description">${cat.desc}</div>`;
    grid.appendChild(card);
  });
}
renderCategories();

// --- Render Seminar Cards --- //
function renderSeminars(list = seminars) {
  const grid = document.getElementById('seminarsGrid');
  if (!grid) return;

  grid.innerHTML = '';
  list.forEach(sem => {
    const card = document.createElement('div');
    card.className = 'seminar-card';
    card.innerHTML = `
      <div class="seminar-card__header">
        <span class="seminar-card__category">${sem.category}</span>
        <h3 class="seminar-card__title">${sem.title}</h3>
      </div>
      <div class="seminar-card__meta">${sem.duration}</div>
      <div class="seminar-card__description">${sem.description}</div>
      <div class="seminar-card__footer">
        <div>
          <strong>Επόμενες διαθέσιμες ημερομηνίες:</strong>
          <div>${sem.dates.map(d=>`<span>${d}</span>`).join(' | ')}</div>
        </div>
      </div>
    `;
    grid.appendChild(card);
  });
}
renderSeminars();

// --- Search & Filter --- //
document.getElementById('searchInput').oninput = function() {
  const val = this.value.toLowerCase();
  renderSeminars(
    seminars.filter(sem =>
      sem.title.toLowerCase().includes(val) ||
      sem.description.toLowerCase().includes(val)
    )
  );
};

// --- Admin Panel Logic --- //
const adminBtn = document.getElementById("adminLoginBtn");
const adminPanel = document.getElementById("adminPanel");
const closeAdminBtn = document.getElementById("closeAdminBtn");
const uploadExcelBtn = document.getElementById("uploadExcelBtn");
const excelFileInput = document.getElementById("excelFileInput");

adminBtn.onclick = () => {
  document.getElementById("adminLoginModal").style.display = "flex";
};

closeAdminBtn.onclick = () => {
  adminPanel.style.display = "none";
};

document.getElementById("closeAdminLoginModal").onclick = () => {
  document.getElementById("adminLoginModal").style.display = "none";
};

document.getElementById("adminLoginForm").onsubmit = function(e) {
  e.preventDefault();
  const user = this.adminUsername.value;
  const pass = this.adminPassword.value;
  if (user === "admin" && pass === "admin") {
    document.getElementById("adminLoginModal").style.display = "none";
    adminPanel.style.display = "block";
    renderAdminSeminars();
  } else {
    alert("Λανθασμένα στοιχεία!");
  }
};

document.getElementById("cancelAdminLogin").onclick = () => {
  document.getElementById("adminLoginModal").style.display = "none";
};

function renderAdminSeminars() {
  const list = document.getElementById("adminSeminars");
  list.innerHTML = '';
  seminars.forEach(sem => {
    const el = document.createElement("div");
    el.className = "admin-seminar-item";
    el.innerHTML = `<div>
      <h4>${sem.title}</h4>
      <p>${sem.category} • ${sem.duration} •
         Ημ/νίες: ${sem.dates.join(', ')}</p>
    </div>`;
    list.appendChild(el);
  });
}

uploadExcelBtn.onclick = () => excelFileInput.click();

excelFileInput.onchange = function(e) {
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(ev) {
    const data = new Uint8Array(ev.target.result);
    const workbook = XLSX.read(data, {type:'array'});
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet);

    seminars = rows.map((row, idx) => ({
      id: idx+1,
      category: row['Category'] || 'Άγνωστη',
      title: row['Title'] || 'Χωρίς τίτλο',
      description: row['Description'] || '',
      duration: row['Duration'] || '',
      dates: (row['Dates']||'').split('|').map(d=>d.trim()),
      objectives: (row['Objectives']||'').split('|').map(obj => obj.trim()),
      prerequisites: row['Prerequisites'] || ''
    }));

    localStorage.setItem('seminars', JSON.stringify(seminars));
    renderSeminars();
    renderAdminSeminars();
    alert("Τα σεμινάρια φορτώθηκαν από το αρχείο!");
  };
  reader.readAsArrayBuffer(file);
};

document.getElementById("exportDataBtn").onclick = function() {
  const blob = new Blob([JSON.stringify(seminars, null, 2)], {type:'application/json'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = "seminars.json";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
};

window.onload = function() {
  showSection("home");
};
