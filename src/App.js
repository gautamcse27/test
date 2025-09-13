import React, { useState, useEffect } from 'react';
import * as XLSX from 'xlsx';

function AdminDashboard() {
  const [activeTab, setActiveTab] = useState('add'); // tabs: add, list, search, attendance

  const [pinNo, setPinNo] = useState('');
  const [latitude, setLatitude] = useState('');
  const [longitude, setLongitude] = useState('');
  const [allowedRadius, setAllowedRadius] = useState('');
  const [statusMessage, setStatusMessage] = useState('');
  const [loading, setLoading] = useState(false);
  const [fileStatus, setFileStatus] = useState('');

  const [users, setUsers] = useState([]);
  const [attendanceRecords, setAttendanceRecords] = useState([]);
  const [searchResult, setSearchResult] = useState(null);

  const API_BASE = 'http://localhost:3000'; // Change to your backend base URL

  // Load all users/geofences for list tab
  const loadUsers = async () => {
    setLoading(true);
    try {
      const res = await fetch(`${API_BASE}/user-geofence`); // Add GET /user-geofence in backend to fetch all
      if (res.ok) {
        const data = await res.json();
        setUsers(data);
      } else {
        setStatusMessage('Failed to load users.');
      }
    } catch {
      setStatusMessage('Network error loading users.');
    }
    setLoading(false);
  };

  // Load all attendance records for attendance tab
  const loadAttendance = async () => {
    setLoading(true);
    try {
      const res = await fetch(`${API_BASE}/attendance`);
      if (res.ok) {
        const data = await res.json();
        setAttendanceRecords(data);
      } else {
        setStatusMessage('Failed to load attendance records.');
      }
    } catch {
      setStatusMessage('Network error loading attendance.');
    }
    setLoading(false);
  };

  // Call load functions when tabs change
  useEffect(() => {
    setStatusMessage('');
    if (activeTab === 'list') {
      loadUsers();
    } else if (activeTab === 'attendance') {
      loadAttendance();
    } else if (activeTab === 'add') {
      clearForm();
    } else if (activeTab === 'search') {
      setSearchResult(null);
    }
  }, [activeTab]);

  const clearForm = () => {
    setPinNo('');
    setLatitude('');
    setLongitude('');
    setAllowedRadius('');
    setStatusMessage('');
  };

  // Search user by pinNo including attendance
  const handleSearch = async () => {
    setStatusMessage('');
    setSearchResult(null);
    if (!pinNo) {
      setStatusMessage('Enter Pin No to search');
      return;
    }
    setLoading(true);
    try {
      const userRes = await fetch(`${API_BASE}/user-geofence/${pinNo}`);
      const attendanceRes = await fetch(`${API_BASE}/attendance/${pinNo}`);
      if (userRes.ok && attendanceRes.ok) {
        const userData = await userRes.json();
        const attendanceData = await attendanceRes.json();
        setSearchResult({ user: userData, attendance: attendanceData });
        setStatusMessage('User and attendance loaded.');
      } else {
        setStatusMessage('User or attendance data not found.');
      }
    } catch {
      setStatusMessage('Network error while fetching data');
    }
    setLoading(false);
  };

  // Add/Edit geofence (same as before)
  const handleSubmit = async (e) => {
    e.preventDefault();
    setStatusMessage('');
    if (!pinNo || !latitude || !longitude || !allowedRadius) {
      setStatusMessage('Please fill all fields.');
      return;
    }
    const payload = {
      pinNo,
      latitude: parseFloat(latitude),
      longitude: parseFloat(longitude),
      allowedRadiusMeters: parseFloat(allowedRadius),
    };
    setLoading(true);
    try {
      const response = await fetch(`${API_BASE}/user-geofence`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });

      if (response.ok) {
        setStatusMessage('Geofence info saved successfully.');
      } else {
        const errorData = await response.json();
        setStatusMessage(`Error: ${errorData.message || 'Failed to save'}`);
      }
    } catch (error) {
      setStatusMessage(`Network error: ${error.message}`);
    }
    setLoading(false);
  };

  // Excel upload handlers (same as before)
  const handleFileUpload = (e) => {
    setFileStatus('');
    const file = e.target.files[0];
    if (!file) {
      setFileStatus('No file selected');
      return;
    }
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target.result;
      const workbook = XLSX.read(data, { type: 'binary' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet);
      const validData = jsonData.filter(item =>
        item.pinNo && item.latitude && item.longitude && item.allowedRadiusMeters
      );
      if (!validData.length) {
        setFileStatus('No valid data found in Excel.');
        return;
      }
      uploadBulkGeofence(validData);
    };
    reader.onerror = () => {
      setFileStatus('Failed to read file.');
    };
    reader.readAsBinaryString(file);
  };

  const uploadBulkGeofence = async (data) => {
    try {
      const response = await fetch(`${API_BASE}/user-geofence/bulk`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ data }),
      });
      if (response.ok) {
        setFileStatus('Bulk geofence data uploaded successfully.');
      } else {
        const body = await response.json();
        setFileStatus(`Upload error: ${body.message || 'Failed to upload'}`);
      }
    } catch (err) {
      setFileStatus(`Network error: ${err.message}`);
    }
  };

  // Styles
  const inputStyle = {
    width: '100%',
    padding: '8px',
    marginTop: '4px',
    borderRadius: '4px',
    border: '1px solid #ccc',
    boxSizing: 'border-box'
  };
  const labelStyle = { fontWeight: 600, display: 'block' };
  const buttonStyle = {
    padding: '10px 20px',
    backgroundColor: '#007bff',
    border: 'none',
    borderRadius: '4px',
    color: 'white',
    cursor: loading ? 'not-allowed' : 'pointer',
    opacity: loading ? 0.6 : 1,
    marginTop: '12px'
  };
  const tabStyle = {
    display: 'inline-block',
    padding: '10px 16px',
    marginRight: 8,
    cursor: 'pointer',
    borderBottom: activeTab === 'add' ? '3px solid #007bff' : 'none'
  };
  const activeTabStyle = { fontWeight: 'bold', borderBottom: '3px solid #007bff' };

  return (
    <div style={{ maxWidth: 900, margin: '30px auto', fontFamily: "'Segoe UI', Tahoma, Geneva, Verdana, sans-serif" }}>
      <h1 style={{ textAlign: 'center', marginBottom: 24 }}>Admin Geofence Dashboard</h1>

      {/* Tabs menu */}
      <div style={{ marginBottom: 24, borderBottom: '1px solid #ddd' }}>
        {['add', 'list', 'search', 'attendance'].map(tab => (
          <span
            key={tab}
            onClick={() => setActiveTab(tab)}
            style={{
              ...tabStyle,
              borderBottom: activeTab === tab ? '3px solid #007bff' : 'none',
              fontWeight: activeTab === tab ? 'bold' : 'normal',
              color: activeTab === tab ? '#007bff' : '#333'
            }}
          >
            {tab === 'add' && 'Add / Edit Geofence'}
            {tab === 'list' && 'All Users'}
            {tab === 'search' && 'Search User'}
            {tab === 'attendance' && 'Attendance Records'}
          </span>
        ))}
      </div>

      {activeTab === 'add' && (
        <div style={{ maxWidth: 450, margin: '0 auto', padding: 20, border: '1px solid #ddd', borderRadius: 6, boxShadow: '0 2px 5px #ccc' }}>
          <form onSubmit={handleSubmit}>
            <label style={labelStyle}>Pin No:</label>
            <input value={pinNo} onChange={e => setPinNo(e.target.value)} style={inputStyle} />

            <label style={labelStyle}>Latitude:</label>
            <input type="number" step="any" value={latitude} onChange={e => setLatitude(e.target.value)} style={inputStyle} />

            <label style={labelStyle}>Longitude:</label>
            <input type="number" step="any" value={longitude} onChange={e => setLongitude(e.target.value)} style={inputStyle} />

            <label style={labelStyle}>Allowed Radius (meters):</label>
            <input type="number" step="any" value={allowedRadius} onChange={e => setAllowedRadius(e.target.value)} style={inputStyle} />

            <button type="submit" style={buttonStyle} disabled={loading || !pinNo || !latitude || !longitude || !allowedRadius}>
              {loading ? 'Saving...' : 'Save Geofence'}
            </button>

            {statusMessage && <p style={{ marginTop: 15, color: statusMessage.startsWith('Error') ? 'red' : 'green' }}>{statusMessage}</p>}
          </form>

          <hr style={{ margin: '40px 0' }} />

          <h3>Bulk Upload User Geofence (Excel)</h3>
          <input type="file" accept=".xlsx, .xls" onChange={handleFileUpload} />
          <div style={{ marginTop: 10 }}>
            <a href="/template-geofence.xlsx" download="template-geofence.xlsx" style={{ color: '#007bff', textDecoration: 'underline' }}>
              Download Excel Template for Bulk Upload
            </a>
          </div>
          {fileStatus && <p style={{ marginTop: 12, color: fileStatus.startsWith('Upload error') || fileStatus.startsWith('Network') || fileStatus.startsWith('Failed') ? 'red' : 'green' }}>{fileStatus}</p>}
        </div>
      )}

      {activeTab === 'list' && (
        <div>
          <h2>All Users Geofence Info</h2>
          {loading ? <p>Loading...</p> : (
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Pin No</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Latitude</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Longitude</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Allowed Radius (m)</th>
                </tr>
              </thead>
              <tbody>
                {users.length === 0 ? (
                  <tr><td colSpan={4} style={{ padding: 8, textAlign: 'center' }}>No users found</td></tr>
                ) : users.map(user => (
                  <tr key={user.pinNo}>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{user.pinNo}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{user.latitude}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{user.longitude}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{user.allowedRadiusMeters}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}

      {activeTab === 'search' && (
        <div style={{ maxWidth: 450, margin: '0 auto' }}>
          <h2>Search User Geofence and Attendance</h2>
          <input type="text" value={pinNo} onChange={e => setPinNo(e.target.value)} placeholder="Enter Pin No" style={inputStyle} />
          <button onClick={handleSearch} disabled={loading || !pinNo} style={{ ...buttonStyle, marginTop: 10, backgroundColor: '#28a745' }}>
            {loading ? 'Searching...' : 'Search'}
          </button>

          {statusMessage && <p style={{ marginTop: 15, color: statusMessage.startsWith('Error') ? 'red' : 'green' }}>{statusMessage}</p>}

          {searchResult && (
            <div style={{ marginTop: 20 }}>
              <h3>User Geofence Info</h3>
              <p><strong>Pin No:</strong> {searchResult.user.pinNo}</p>
              <p><strong>Latitude:</strong> {searchResult.user.latitude}</p>
              <p><strong>Longitude:</strong> {searchResult.user.longitude}</p>
              <p><strong>Allowed Radius (m):</strong> {searchResult.user.allowedRadiusMeters}</p>

              <h3 style={{ marginTop: 30 }}>Attendance Record</h3>
              {!searchResult.attendance ? (
                <p>No attendance record found.</p>
              ) : (
                <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                  <thead>
                    <tr>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Name</th>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Mobile</th>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Latitude</th>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Longitude</th>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Timestamp</th>
                      <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Marked</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{searchResult.attendance.name}</td>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{searchResult.attendance.mobileNo}</td>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{searchResult.attendance.latitude}</td>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{searchResult.attendance.longitude}</td>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{new Date(searchResult.attendance.timestamp).toLocaleString()}</td>
                      <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{searchResult.attendance.attendanceMarked ? 'Yes' : 'No'}</td>
                    </tr>
                  </tbody>
                </table>
              )}
            </div>
          )}
        </div>
      )}

      {activeTab === 'attendance' && (
        <div>
          <h2>All Attendance Records</h2>
          {loading ? <p>Loading...</p> : (
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Pin No</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Name</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Mobile</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Latitude</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Longitude</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Timestamp</th>
                  <th style={{ borderBottom: '1px solid #ccc', padding: 8 }}>Marked</th>
                </tr>
              </thead>
              <tbody>
                {attendanceRecords.length === 0 ? (
                  <tr><td colSpan={7} style={{ padding: 8, textAlign: 'center' }}>No attendance records found</td></tr>
                ) : attendanceRecords.map(record => (
                  <tr key={record.pinNo + record.timestamp}>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.pinNo}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.name}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.mobileNo}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.latitude}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.longitude}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{new Date(record.timestamp).toLocaleString()}</td>
                    <td style={{ borderBottom: '1px solid #eee', padding: 8 }}>{record.attendanceMarked ? 'Yes' : 'No'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}
    </div>
  );
}

export default AdminDashboard;
