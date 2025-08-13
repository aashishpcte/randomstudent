import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

export default function App() {
  const [people, setPeople] = useState([]);
  const [picked, setPicked] = useState([]);
  const [chosen, setChosen] = useState(null);
  const [fileUploaded, setFileUploaded] = useState(false);
  const [fileDownloaded, setFileDownloaded] = useState(false);

  // Warn user if they try to close/reload without downloading
  useEffect(() => {
    const handleBeforeUnload = (e) => {
      if (people.length > 0 && !fileDownloaded) {
        e.preventDefault();
        e.returnValue = "⚠ You have not downloaded the file yet!";
      }
    };
    window.addEventListener("beforeunload", handleBeforeUnload);
    return () => {
      window.removeEventListener("beforeunload", handleBeforeUnload);
    };
  }, [people, fileDownloaded]);

  // Handle file upload
  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet);

      // Expecting: RollNo, FirstName, (optional) PresentationStatus
      const list = json.map((row) => ({
        rollNo: row.RollNo,
        firstName: row.StudentName,
        status: row.PresentationStatus || "Not Done",
      }));

      setPeople(list);
      setPicked(list.filter((p) => p.status === "Done"));
      setChosen(null);
      setFileUploaded(true);
      setFileDownloaded(false);
    };
    reader.readAsArrayBuffer(file);
  };

  const pickRandom = () => {
    if (!fileUploaded) {
      alert("⚠ Please upload the updated file first!");
      return;
    }

    const remaining = people.filter((p) => p.status !== "Done");

    if (remaining.length === 0) {
      alert("✅ Everyone has been picked!");
      return;
    }

    const randomIndex = Math.floor(Math.random() * remaining.length);
    const selected = remaining[randomIndex];

    setChosen(selected);

    const updatedPeople = people.map((p) =>
      p.rollNo === selected.rollNo ? { ...p, status: "Done" } : p
    );
    setPeople(updatedPeople);
    setPicked(updatedPeople.filter((p) => p.status === "Done"));
    setFileDownloaded(false); // force them to download updated file
  };

  const resetPicker = () => {
    if (!fileUploaded) {
      alert("⚠ Please upload the updated file first!");
      return;
    }
    const resetList = people.map((p) => ({ ...p, status: "Not Done" }));
    setPeople(resetList);
    setPicked([]);
    setChosen(null);
    setFileDownloaded(false);
  };

  const downloadCSV = () => {
    if (people.length === 0) {
      alert("⚠ No data to download!");
      return;
    }

    const ws = XLSX.utils.json_to_sheet(
      people.map((p) => ({
        RollNo: p.rollNo,
        StudentName: p.firstName,
        PresentationStatus: p.status,
      }))
    );
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Students");
    XLSX.writeFile(wb, "students_with_status.csv");

    setFileDownloaded(true);
  };

  const remainingList = people.filter((p) => p.status !== "Done");

  return (
    <div style={{ padding: "20px", fontFamily: "Arial" }}>
      <h1>🎯  Student Picker</h1>

      <input type="file" accept=".xlsx, .xls, .csv" onChange={handleFileUpload} />

      {people.length > 0 && (
        <>
          <div style={{ marginTop: "20px" }}>
            <button onClick={pickRandom}>Pick Random</button>
            <button onClick={resetPicker} style={{ marginLeft: "10px" }}>
              Reset
            </button>
            <button onClick={downloadCSV} style={{ marginLeft: "10px" }}>
              ⬇ Download CSV
            </button>
          </div>

          {chosen && (
            <h2 style={{ marginTop: "20px" }}>
              🎉 Chosen: {chosen.rollNo} - {chosen.firstName}
            </h2>
          )}

          <div style={{ marginTop: "20px", display: "flex", gap: "50px" }}>
            <div>
              <h3>✅ Done (Picked)</h3>
              <ul>
                {picked.map((p, i) => (
                  <li key={i}>
                    {p.rollNo} - {p.firstName}
                  </li>
                ))}
              </ul>
            </div>

            <div>
              <h3>⏳ Not Done (Remaining)</h3>
              <ul>
                {remainingList.map((p, i) => (
                  <li key={i}>
                    {p.rollNo} - {p.firstName}
                  </li>
                ))}
              </ul>
            </div>
          </div>
        </>
      )}
    </div>
  );
}
