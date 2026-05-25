import { useState } from "react";
import * as XLSX from "xlsx";
import initialUserData from "./user.json";

export default function App() {
  const [excelData, setExcelData] = useState([]);
  const [result, setResult] = useState([]);
  const [minHours, setMinHours] = useState(5);
  const [userData, setUserData] = useState(initialUserData);
  
  // État pour le formulaire de nouvel employé
  const [showNewEmployeeForm, setShowNewEmployeeForm] = useState(false);
  const [newEmployee, setNewEmployee] = useState({
    id: "",
    nom: ""
  });
  const [editMode, setEditMode] = useState(false);
  const [editId, setEditId] = useState(null);

  // =========================
  // Lire fichier Excel
  // =========================
  const handleExcel = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = event.target.result;
      const workbook = XLSX.read(data, { type: "binary" });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const parsedData = XLSX.utils.sheet_to_json(worksheet);
      setExcelData(parsedData);
    };
    reader.readAsBinaryString(file);
  };

  // =========================
  // Convertir timestamp Excel en Date
  // =========================
  const excelTimestampToDate = (timestamp) => {
    const excelEpoch = new Date(1899, 11, 31);
    const daysSinceEpoch = timestamp - 1;
    const milliseconds = daysSinceEpoch * 24 * 60 * 60 * 1000;
    return new Date(excelEpoch.getTime() + milliseconds);
  };

  // =========================
  // Convertir n'importe quel timestamp en Date
  // =========================
  const toDate = (timestamp) => {
    if (!timestamp && timestamp !== 0) return null;
    if (typeof timestamp === 'number') return excelTimestampToDate(timestamp);
    if (timestamp instanceof Date) return timestamp;
    return null;
  };

  // =========================
  // Formater la date et l'heure
  // =========================
  const formatDateTime = (timestamp) => {
    const date = toDate(timestamp);
    if (!date) return "";
    
    const day = date.getDate().toString().padStart(2, '0');
    const month = (date.getMonth() + 1).toString().padStart(2, '0');
    const year = date.getFullYear();
    const hours = date.getHours().toString().padStart(2, '0');
    const minutes = date.getMinutes().toString().padStart(2, '0');
    const seconds = date.getSeconds().toString().padStart(2, '0');
    
    return `${day}/${month}/${year} ${hours}:${minutes}:${seconds}`;
  };

  // =========================
  // Calculer la différence en heures
  // =========================
  const getHoursDifference = (date1, date2) => {
    const diffMs = Math.abs(date2 - date1);
    return diffMs / (1000 * 60 * 60);
  };

  // =========================
  // Déterminer le shift
  // =========================
  const getShift = (timestamp) => {
    const date = toDate(timestamp);
    if (!date) return "UNKNOWN";
    
    const hour = date.getHours();
    if (hour >= 6 && hour < 14) return "SHIFT 1";
    if (hour >= 14 && hour < 22) return "SHIFT 2";
    return "SHIFT 3";
  };

  // =========================
  // Ajouter un nouvel employé
  // =========================
  const addEmployee = () => {
    if (!newEmployee.id || !newEmployee.nom) {
      alert("Veuillez remplir tous les champs");
      return;
    }
    
    // Vérifier si l'ID existe déjà
    if (userData.find(u => String(u.id) === String(newEmployee.id))) {
      alert("Cet ID existe déjà !");
      return;
    }
    
    const newId = parseInt(newEmployee.id);
    const newUser = {
      id: newId,
      nom: newEmployee.nom.toLowerCase()
    };
    
    const updatedUsers = [...userData, newUser].sort((a, b) => a.id - b.id);
    setUserData(updatedUsers);
    
    // Réinitialiser le formulaire
    setNewEmployee({ id: "", nom: "" });
    setShowNewEmployeeForm(false);
    
    alert(`Employé "${newEmployee.nom}" ajouté avec succès !`);
  };

  // =========================
  // Modifier un employé
  // =========================
  const editEmployee = (id, nom) => {
    setEditMode(true);
    setEditId(id);
    setNewEmployee({ id: id, nom: nom });
    setShowNewEmployeeForm(true);
  };

  // =========================
  // Sauvegarder la modification
  // =========================
  const saveEdit = () => {
    if (!newEmployee.nom) {
      alert("Veuillez entrer un nom");
      return;
    }
    
    const updatedUsers = userData.map(u => 
      String(u.id) === String(editId) 
        ? { ...u, nom: newEmployee.nom.toLowerCase() }
        : u
    );
    
    setUserData(updatedUsers);
    setEditMode(false);
    setEditId(null);
    setNewEmployee({ id: "", nom: "" });
    setShowNewEmployeeForm(false);
    
    alert("Employé modifié avec succès !");
  };

  // =========================
  // Supprimer un employé
  // =========================
  const deleteEmployee = (id, nom) => {
    if (window.confirm(`Voulez-vous vraiment supprimer "${nom}" (ID: ${id}) ?`)) {
      const updatedUsers = userData.filter(u => String(u.id) !== String(id));
      setUserData(updatedUsers);
      alert(`Employé "${nom}" supprimé !`);
    }
  };

  // =========================
  // Exporter les utilisateurs vers JSON
  // =========================
  const exportUsersToJSON = () => {
    const dataStr = JSON.stringify(userData, null, 2);
    const blob = new Blob([dataStr], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "user.json";
    a.click();
    URL.revokeObjectURL(url);
  };

  // =========================
  // Analyser les pointages
  // =========================
  const analyzePointages = (data, minHoursRequired) => {
    const groupedByUserAndDay = {};
    
    data.forEach(pointage => {
      const date = toDate(pointage.timestamp);
      if (!date) return;
      
      const dateKey = date.toISOString().split('T')[0];
      const userKey = `${pointage.id}_${dateKey}`;
      
      if (!groupedByUserAndDay[userKey]) {
        groupedByUserAndDay[userKey] = {
          id: pointage.id,
          nom: pointage.nom,
          date: dateKey,
          pointages: []
        };
      }
      
      groupedByUserAndDay[userKey].pointages.push({
        timestamp: pointage.timestamp,
        date: date,
        dateTimeFormatted: pointage.dateTimeFormatted,
        shift: pointage.shift
      });
    });
    
    const results = [];
    
    Object.values(groupedByUserAndDay).forEach(group => {
      const sortedPointages = group.pointages.sort((a, b) => a.date - b.date);
      
      let entryDate = null;
      let hasValidExit = false;
      
      for (let i = 0; i < sortedPointages.length; i++) {
        const current = sortedPointages[i];
        const currentDate = current.date;
        let type = "";
        let status = "";
        let hoursDiff = null;
        
        if (entryDate !== null && hasValidExit) {
          type = "IGNORÉ";
          status = "⏭️ DÉJÀ SORTIE (pointage après la sortie)";
        }
        else if (entryDate === null) {
          type = "ENTRÉE";
          status = "✅ ENTRÉE";
          entryDate = currentDate;
        }
        else if (entryDate !== null && !hasValidExit) {
          hoursDiff = getHoursDifference(entryDate, currentDate);
          
          if (hoursDiff >= minHoursRequired) {
            type = "SORTIE";
            status = `🔴 SORTIE (${hoursDiff.toFixed(1)}h après entrée)`;
            hasValidExit = true;
          }
          else {
            type = "IGNORÉ";
            status = `⏭️ POINTAGE INTERMÉDIAIRE IGNORÉ (seulement ${hoursDiff.toFixed(1)}h après entrée)`;
          }
        }
        
        results.push({
          id: group.id,
          nom: group.nom,
          date: group.date,
          dateTimeFormatted: formatDateTime(current.timestamp),
          heure: currentDate.getHours(),
          minutes: currentDate.getMinutes(),
          shift: getShift(current.timestamp),
          type: type,
          status: status,
          ordre: i + 1,
          hoursDiff: hoursDiff,
          isIgnored: (type === "IGNORÉ")
        });
      }
    });
    
    return results.sort((a, b) => {
      if (a.date !== b.date) return a.date.localeCompare(b.date);
      return a.ordre - b.ordre;
    });
  };

  // =========================
  // Générer le tableau
  // =========================
  const generateTable = () => {
    if (excelData.length === 0) {
      alert("Veuillez d'abord importer un fichier Excel");
      return;
    }

    const convertedData = excelData.map((row) => {
      const user = userData.find((u) => String(u.id) === String(row.id));
      const timestamp = row.time || row.heure || row.horaire || row.TIME || row.date_time;
      
      return {
        id: row.id,
        nom: user ? user.nom : "Utilisateur introuvable",
        timestamp: timestamp,
        dateTimeFormatted: formatDateTime(timestamp),
        shift: getShift(timestamp),
      };
    });

    const analyzed = analyzePointages(convertedData, minHours);
    setResult(analyzed);
  };

  return (
    <div style={{ padding: "20px", fontFamily: "Arial" }}>
      <h1>Gestion Pointage - Entrée / Sortie</h1>
      
      {/* Section Gestion des Employés */}
      <div style={{ 
        marginBottom: "20px", 
        padding: "15px", 
        backgroundColor: "#e8f5e9", 
        borderRadius: "8px",
        border: "1px solid #4CAF50"
      }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "10px" }}>
          <h3 style={{ margin: 0 }}>👥 Gestion des Employés</h3>
          <div>
            <button
              onClick={() => {
                setEditMode(false);
                setNewEmployee({ id: "", nom: "" });
                setShowNewEmployeeForm(!showNewEmployeeForm);
              }}
              style={{
                padding: "8px 16px",
                backgroundColor: "#4CAF50",
                color: "white",
                border: "none",
                borderRadius: "4px",
                cursor: "pointer",
                marginRight: "10px"
              }}
            >
              {showNewEmployeeForm ? "❌ Annuler" : "+ Nouvel Employé"}
            </button>
            <button
              onClick={exportUsersToJSON}
              style={{
                padding: "8px 16px",
                backgroundColor: "#2196F3",
                color: "white",
                border: "none",
                borderRadius: "4px",
                cursor: "pointer"
              }}
            >
              💾 Exporter JSON
            </button>
          </div>
        </div>
        
        {/* Formulaire d'ajout/modification */}
        {showNewEmployeeForm && (
          <div style={{ 
            marginTop: "15px", 
            padding: "15px", 
            backgroundColor: "white", 
            borderRadius: "4px",
            border: "1px solid #ddd"
          }}>
            <h4>{editMode ? "✏️ Modifier l'employé" : "➕ Nouvel employé"}</h4>
            <div style={{ display: "flex", gap: "10px", flexWrap: "wrap" }}>
              <input
                type="number"
                placeholder="ID"
                value={newEmployee.id}
                onChange={(e) => setNewEmployee({ ...newEmployee, id: e.target.value })}
                disabled={editMode}
                style={{
                  padding: "8px",
                  border: "1px solid #ddd",
                  borderRadius: "4px",
                  flex: "1",
                  minWidth: "100px"
                }}
              />
              <input
                type="text"
                placeholder="Nom complet"
                value={newEmployee.nom}
                onChange={(e) => setNewEmployee({ ...newEmployee, nom: e.target.value })}
                style={{
                  padding: "8px",
                  border: "1px solid #ddd",
                  borderRadius: "4px",
                  flex: "2",
                  minWidth: "200px"
                }}
              />
              <button
                onClick={editMode ? saveEdit : addEmployee}
                style={{
                  padding: "8px 16px",
                  backgroundColor: editMode ? "#FF9800" : "#4CAF50",
                  color: "white",
                  border: "none",
                  borderRadius: "4px",
                  cursor: "pointer"
                }}
              >
                {editMode ? "💾 Sauvegarder" : "✅ Ajouter"}
              </button>
            </div>
          </div>
        )}
        
        {/* Liste des employés */}
        <div style={{ marginTop: "15px", maxHeight: "200px", overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "14px" }}>
            <thead>
              <tr style={{ backgroundColor: "#c8e6c9" }}>
                <th style={{ padding: "8px", textAlign: "left" }}>ID</th>
                <th style={{ padding: "8px", textAlign: "left" }}>Nom</th>
                <th style={{ padding: "8px", textAlign: "center" }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {userData.map((user) => (
                <tr key={user.id} style={{ borderBottom: "1px solid #ddd" }}>
                  <td style={{ padding: "8px" }}>{user.id}</td>
                  <td style={{ padding: "8px" }}>{user.nom}</td>
                  <td style={{ padding: "8px", textAlign: "center" }}>
                    <button
                      onClick={() => editEmployee(user.id, user.nom)}
                      style={{
                        padding: "4px 8px",
                        marginRight: "5px",
                        backgroundColor: "#FF9800",
                        color: "white",
                        border: "none",
                        borderRadius: "4px",
                        cursor: "pointer",
                        fontSize: "12px"
                      }}
                    >
                      ✏️
                    </button>
                    <button
                      onClick={() => deleteEmployee(user.id, user.nom)}
                      style={{
                        padding: "4px 8px",
                        backgroundColor: "#f44336",
                        color: "white",
                        border: "none",
                        borderRadius: "4px",
                        cursor: "pointer",
                        fontSize: "12px"
                      }}
                    >
                      🗑️
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ marginTop: "10px", fontSize: "12px", color: "#666" }}>
          Total: {userData.length} employés
        </div>
      </div>

      <p style={{ color: "#666", marginBottom: "20px" }}>
        📌 Règles :<br/>
        - 1er pointage = ENTRÉE<br/>
        - 2ème pointage = SORTIE (seulement si après minimum {minHours} heures)<br/>
        - Pointages entre entrée et sortie = IGNORÉS<br/>
        - Pointages après la sortie = IGNORÉS
      </p>

      {/* Configuration durée minimum */}
      <div style={{ marginBottom: "20px", padding: "15px", backgroundColor: "#f0f0f0", borderRadius: "8px" }}>
        <label style={{ fontWeight: "bold" }}>
          ⏱️ Durée minimum entre entrée et sortie : 
          <input
            type="number"
            value={minHours}
            onChange={(e) => setMinHours(parseFloat(e.target.value))}
            style={{ marginLeft: "10px", padding: "5px", width: "70px", fontSize: "16px" }}
            step="0.5"
          />
          <span style={{ marginLeft: "5px" }}>heures</span>
        </label>
      </div>

      {/* Upload Excel */}
      <div style={{ marginBottom: "20px" }}>
        <h3>📂 Importer fichier Excel</h3>
        <input type="file" accept=".xlsx,.xls" onChange={handleExcel} />
      </div>

      {/* Informations */}
      <div style={{ marginBottom: "20px", color: "green" }}>
        ✅ {userData.length} utilisateurs chargés
      </div>

      {excelData.length > 0 && (
        <div style={{ marginBottom: "20px", color: "blue" }}>
          📊 {excelData.length} pointages chargés
        </div>
      )}

      {/* Bouton Générer */}
      <button
        onClick={generateTable}
        style={{
          padding: "10px 20px",
          cursor: "pointer",
          fontSize: "16px",
          backgroundColor: "#4CAF50",
          color: "white",
          border: "none",
          borderRadius: "4px",
          marginBottom: "20px"
        }}
      >
        Analyser Entrées / Sorties
      </button>

      {/* Tableau des résultats */}
      {result.length > 0 && (
        <div>
          <h2>📋 Résultats des pointages</h2>
          <table
            border="1"
            cellPadding="10"
            style={{
              marginTop: "10px",
              borderCollapse: "collapse",
              width: "100%",
            }}
          >
            <thead>
              <tr style={{ backgroundColor: "#f2f2f2" }}>
                <th>ID</th>
                <th>Nom</th>
                <th>Date</th>
                <th>Heure Pointage</th>
                <th>Shift</th>
                <th>Type</th>
                <th>Statut</th>
              </tr>
            </thead>
            <tbody>
              {result.map((item, index) => (
                <tr
                  key={index}
                  style={{
                    backgroundColor: item.isIgnored
                      ? "#f5f5f5"
                      : item.type === "ENTRÉE"
                      ? "#e8f5e9"
                      : "#c8e6c9",
                    opacity: item.isIgnored ? 0.6 : 1,
                  }}
                >
                  <td>{item.id}</td>
                  <td>{item.nom}</td>
                  <td>{item.date}</td>
                  <td>{`${item.heure.toString().padStart(2, '0')}:${item.minutes.toString().padStart(2, '0')}`}</td>
                  <td>
                    <span
                      style={{
                        padding: "3px 8px",
                        borderRadius: "4px",
                        backgroundColor:
                          item.shift === "SHIFT 1"
                            ? "#4CAF50"
                            : item.shift === "SHIFT 2"
                            ? "#FF9800"
                            : "#9C27B0",
                        color: "white",
                        fontWeight: "bold",
                      }}
                    >
                      {item.shift}
                    </span>
                  </td>
                  <td>
                    <strong
                      style={{
                        color:
                          item.type === "ENTRÉE"
                            ? "green"
                            : item.type === "SORTIE"
                            ? "red"
                            : "#999",
                      }}
                    >
                      {item.type}
                    </strong>
                  </td>
                  <td>{item.status}</td>
                </tr>
              ))}
            </tbody>
          </table>

          {/* Résumé */}
          <div
            style={{
              marginTop: "20px",
              padding: "15px",
              backgroundColor: "#e3f2fd",
              borderRadius: "8px",
            }}
          >
            <h3>📊 Résumé</h3>
            <p>✅ ENTRÉES valides : {result.filter((r) => r.type === "ENTRÉE").length}</p>
            <p>🔴 SORTIES valides : {result.filter((r) => r.type === "SORTIE").length}</p>
            <p>⏭️ Pointages IGNORÉS : {result.filter((r) => r.isIgnored).length}</p>
            <p>📅 Nombre de jours traités : {[...new Set(result.map((r) => r.date))].length}</p>
            <p>👥 Nombre d'utilisateurs : {[...new Set(result.map((r) => r.id))].length}</p>
          </div>
        </div>
      )}
    </div>
  );
}