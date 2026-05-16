let excelData = [];
let chart;

document
  .getElementById("excelFile")
  .addEventListener("change", handleFile);

document
  .getElementById("showAllBtn")
  .addEventListener("click", () => {

    displayTable(excelData);

  });

function handleFile(e){

  const file = e.target.files[0];

  if(!file) return;

  const reader = new FileReader();

  reader.onload = function(event){

    const data =
      new Uint8Array(event.target.result);

    const workbook =
      XLSX.read(data, {
        type:"array"
      });

    const sheetName =
      workbook.SheetNames[0];

    const worksheet =
      workbook.Sheets[sheetName];

    excelData =
      XLSX.utils.sheet_to_json(worksheet);

    loadDashboard(excelData);
  };

  reader.readAsArrayBuffer(file);
}

function loadDashboard(data){

  updateDashboard(data);

  createClientCards(data);

  displayTable(data);

  createChart(data);
}

function updateDashboard(data){

  let totalExpense = 0;
  let totalAdvance = 0;

  data.forEach(row => {

    totalExpense += Number(
      row["Expense"] || 0
    );

    totalAdvance += Number(
      row["IOU"] || 0
    );
  });

  const remainingBalance =
    totalAdvance - totalExpense;

  document.getElementById(
    "totalTrips"
  ).innerText = data.length;

  document.getElementById(
    "totalExpense"
  ).innerText =
    `₹${totalExpense}`;

  document.getElementById(
    "totalAdvance"
  ).innerText =
    `₹${totalAdvance}`;

  document.getElementById(
    "remainingBalance"
  ).innerText =
    `₹${remainingBalance}`;
}

function createClientCards(data){

  const container =
    document.getElementById("clientCards");

  container.innerHTML = "";

  const clients = {};

  data.forEach(row => {

    const client =
      row["Client Name"] || "Unknown";

    if(!clients[client]){

      clients[client] = {
        expense:0,
        advance:0
      };
    }

    clients[client].expense +=
      Number(row["Expense"] || 0);

    clients[client].advance +=
      Number(row["IOU"] || 0);
  });

  Object.keys(clients).forEach(client => {

    const expense =
      clients[client].expense;

    const advance =
      clients[client].advance;

    const balance =
      advance - expense;

    const card =
      document.createElement("div");

    card.className = "client-card";

    card.innerHTML = `

      <h3>${client}</h3>

      <p>
        Expense:
        ₹${expense}
      </p>

      <p>
        Advance:
        ₹${advance}
      </p>

      <p class="balance">
        Balance:
        ₹${balance}
      </p>

      <button class="details-btn">
        View Details
      </button>

    `;

    const button =
      card.querySelector(".details-btn");

    button.onclick = () => {

      const filteredData =
        excelData.filter(row => {

          return row["Client Name"] === client;

        });

      displayTable(filteredData);
    };

    container.appendChild(card);
  });
}

function displayTable(data){

  const tbody =
    document.querySelector("#dataTable tbody");

  tbody.innerHTML = "";

  data.forEach((row, index) => {

    const expense =
      Number(row["Expense"] || 0);

    const advance =
      Number(row["IOU"] || 0);

    const balance =
      advance - expense;

    const tr =
      document.createElement("tr");

    tr.innerHTML = `

      <td>${row.Date || ""}</td>

      <td>${row["Client Name"] || ""}</td>

      <td>${row["Travel Type"] || ""}</td>

      <td>${row.Food || ""}</td>

      <td>${row["Transfer Type"] || ""}</td>

      <td>
        <input
          type="number"
          class="expense-input"
          value="${expense}"
          onchange="updateExpense(${index}, this.value)"
        >
      </td>

      <td>
        <input
          type="number"
          class="advance-input"
          value="${advance}"
          onchange="updateAdvance(${index}, this.value)"
        >
      </td>

      <td class="balance">
        ₹${balance}
      </td>

      <td>${row.Description || ""}</td>

      <td>${row.Receipt || ""}</td>

    `;

    tbody.appendChild(tr);
  });
}

function updateExpense(index, value){

  excelData[index]["Expense"] =
    Number(value);

  loadDashboard(excelData);
}

function updateAdvance(index, value){

  excelData[index]["IOU"] =
    Number(value);

  loadDashboard(excelData);
}

function createChart(data){

  const ctx =
    document.getElementById("expenseChart");

  const labels = [];
  const expenses = [];

  data.forEach(row => {

    labels.push(
      row["Client Name"] || "Unknown"
    );

    expenses.push(
      row["Expense"] || 0
    );
  });

  if(chart){
    chart.destroy();
  }

  chart = new Chart(ctx, {

    type:"bar",

    data:{

      labels:labels,

      datasets:[{

        label:"Expenses",

        data:expenses,

        borderWidth:1
      }]
    },

    options:{
      responsive:true
    }
  });
}