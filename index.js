const express = require('express');
const xlsx = require('xlsx');
const ejs = require('ejs');
const path = require('path');
const axios = require('axios');

const EXCEL_FILE_PATH = path.join(__dirname, 'test.xlsx');

const app = express();
app.set('views', path.join(__dirname, 'views'));
app.set('view engine', 'ejs');

app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.use(express.static(path.join(__dirname, 'views/public')));

function getWorkbookData() {
  const workbook = xlsx.readFile(EXCEL_FILE_PATH);
  const worksheet = workbook.Sheets[workbook.SheetNames[0]];
  const data = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

  return { workbook, worksheet, data };
}

function findRowsByTerm(searchTerm) {
  const normalizedTerm = searchTerm?.toString().trim().toLowerCase();
  const { data } = getWorkbookData();

  if (!normalizedTerm) {
    return { columns: data[0] ?? [], rows: [] };
  }

  const rows = data
    .slice(1)
    .filter(row => row.some(cell => cell?.toString().toLowerCase().includes(normalizedTerm)));

  return { columns: data[0] ?? [], rows };
}

app.get('/search', (req, res) => {
  const { columns, rows } = findRowsByTerm(req.query.term);
  const noResults = rows.length === 0;

  res.render('results', { columns, rows, noResults });
});

async function fetchShabbatTimes() {
  try {
    const response = await axios.get('https://www.hebcal.com/shabbat?cfg=json&geonameid=3448439&M=on');
    const data = response.data;
    // כאן תוכל לעבד את התוצאות שנמצאות במשתנה data
  
    return data.items;
  } catch (error) {
    console.error(error);
    return null;
  }
}





app.get('/', async (req, res) => {
  try {
    const { data } = getWorkbookData();

    const formFields = (data[0] ?? []).map(column => {
      return `<input type="text" name="${column}" placeholder="${column}" required>`;
    });

    const formHTML = `
      <div id="id01" class="modal">
        <form id="addBookForm" action="/add-book" method="POST" onsubmit="writeToExcel(event)">
          <h1>נא להכניס ספר חדש</h1>
          ${formFields.join('\n')}
          <button type="submit" class="btn btn-primary">הוסף ספר</button>
        </form>
      </div>
    `;

    const shabbatData = await fetchShabbatTimes();

    res.render('search-form', { shabbatData, formHTML });
  } catch (error) {
    console.error(error);
    res.render('search-form', { shabbatData: null });
  }
});

app.post('/search', (req, res) => {
  const { columns, rows } = findRowsByTerm(req.body.term);
  const noResults = rows.length === 0;

  res.render('results', { columns, rows, noResults });
});

// Function to write form data to Excel
app.post('/write-to-excel', (req, res) => {
  const data = req.body; // נתוני הטופס שנשלחו
  console.log(data);
  const { workbook, worksheet } = getWorkbookData();
  xlsx.utils.sheet_add_json(worksheet, [data], { skipHeader: true, origin: -1 });
  xlsx.writeFile(workbook, EXCEL_FILE_PATH);
  res.sendStatus(200); // תשובת ההצלחה של הבקשה
});


function writeToExcel(event) {
  event.preventDefault(); // Prevent form submission

  // Get form data
  const form = document.getElementById('addBookForm');
  const formData = new FormData(form);

  // Convert form data to JSON object
  const jsonData = {};
  formData.forEach((value, key) => {
    jsonData[key] = value;
  });

  // Send the JSON data to the server for writing to Excel
  fetch('/write-to-excel', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json'
    },
    body: JSON.stringify(jsonData)
  })
  .then(response => {
    // Handle response from the server
    if (response.ok) {
      alert('הנתונים נכתבו בהצלחה לקובץ אקסל');
    } else {
      alert('אירעה שגיאה בכתיבת הנתונים לקובץ אקסל');
    }
  })
  .catch(error => {
    console.error('אירעה שגיאה:', error);
    alert('אירעה שגיאה בכתיבת הנתונים לקובץ אקסל');
  });
}

app.post('/add-book', (req, res) => {
  const data = req.body; // נתוני הטופס שנשלחו
  console.log(data);
  const { workbook, worksheet } = getWorkbookData();
  xlsx.utils.sheet_add_json(worksheet, [data], { skipHeader: true, origin: -1 });
  xlsx.writeFile(workbook, EXCEL_FILE_PATH);
  res.redirect('/'); // Redirect the user back to the home page
});

app.post('/delete-row', (req, res) => {
  const rowIndex = req.body.rowIndex;
  console.log("rowIndex:", rowIndex);
  const { workbook, data } = getWorkbookData();

  // מחיקת השורה מהמערך
  data.splice(rowIndex, 1);

  // כתיבת המערך המעודכן לגיליון האקסל
  const newWorksheet = xlsx.utils.aoa_to_sheet(data);
  workbook.Sheets[workbook.SheetNames[0]] = newWorksheet;

  // שמירת הגיליון המעודכן לקובץ
  xlsx.writeFile(workbook, EXCEL_FILE_PATH);

  res.redirect('/');
});







const port = 3000;
app.listen(port, () => {
  console.log(`Server listening on port ${port}`);
});
