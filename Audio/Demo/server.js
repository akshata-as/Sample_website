const express = require('express');
const bodyParser = require('body-parser');
const mysql = require('mysql2');
const cors = require('cors');
const path = require('path');
const ExcelJS = require('exceljs');

const app = express();

// Configure CORS
app.use(cors({
    origin: '*',
    methods: ['GET', 'POST'],
    allowedHeaders: ['Content-Type']
}));

app.use(bodyParser.json());

// Serve static files from the public directory
app.use(express.static(path.join(__dirname, 'public')));

// Serve Login.html at root
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'Login.html'));
});

// Serve dashboard.html
app.get('/dashboard', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'dashboard.html'));
});

// Configure your MySQL connection
const db = mysql.createConnection({
    host: 'localhost',
    user: 'root', // <-- replace with your MySQL username
    password: 'Rocky@51201', // <-- replace with your MySQL password
    database: 'audio' // <-- replace with your database name
});

db.connect(err => {
    if (err) {
        console.error('MySQL connection error:', err);
        process.exit(1);
    }
    console.log('MySQL Connected!');
});

// Endpoint to get all equipment data
app.get('/api/devices', (req, res) => {
    const filters = req.query;
    let sql = 'SELECT * FROM devices';
    const params = [];
    const conditions = [];

    if (filters.institutionDepartmentFilter) {
        conditions.push('institute_department = ?');
        params.push(filters.institutionDepartmentFilter);
    }
    if (filters.locationFilter) {
        conditions.push('location = ?');
        params.push(filters.locationFilter);
    }
    if (filters.typeFilter) {
        conditions.push('type = ?');
        params.push(filters.typeFilter);
    }
    if (filters.modelFilter) {
        conditions.push('model LIKE ?');
        params.push('%' + filters.modelFilter + '%');
    }
    if (filters.productNameFilter) {
        conditions.push('product_name LIKE ?');
        params.push('%' + filters.productNameFilter + '%');
    }
    if (filters.yearFilter) {
        conditions.push('year_of_procurement = ?');
        params.push(filters.yearFilter);
    }
    // General search across multiple fields (example, can be expanded)
    if (filters.equipmentSearch) {
        const searchTerm = '%' + filters.equipmentSearch + '%';
        conditions.push('(institute_department LIKE ? OR location LIKE ? OR type LIKE ? OR room_no LIKE ? OR serial_no LIKE ? OR model LIKE ? OR brand_name LIKE ? OR product_name LIKE ? OR po_number LIKE ? OR remarks LIKE ?)');
        // Push searchTerm for each field in the OR clause
        params.push(searchTerm, searchTerm, searchTerm, searchTerm, searchTerm, searchTerm, searchTerm, searchTerm, searchTerm, searchTerm);
    }

    if (conditions.length > 0) {
        sql += ' WHERE ' + conditions.join(' AND ');
    }

    console.log('Executing SQL:', sql, ' with params:', params);

    db.query(sql, params, (err, results) => {
        if (err) {
            console.error('Fetch error:', err);
            res.status(500).send('Database error');
        } else {
            res.json(results);
        }
    });
});

// Endpoint to receive form data
app.post('/api/devices', (req, res) => {
    console.log('Received equipment data:', req.body);
    const data = req.body;
    const sql = `INSERT INTO devices (
        institute_department, location, type, room_no, serial_no, model, brand_name, product_name, quantity,
        year_of_procurement, warranty_date, po_number, installation_date, cost, order_date,
        invoice_date, remarks
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`;
    
    db.query(sql, [
        data.institution, data.location, data.type, data.roomNo, data.serialNo, data.model, data.brandName, data.productName, data.quantity,
        data.procurementYear, data.warrantyDate, data.poNumber, data.installDate, data.cost, data.orderDate,
        data.invoiceDate, data.remarks
    ], (err, result) => {
        if (err) {
            console.error('Insert error:', err);
            res.status(500).json({ error: 'Database error', details: err.message });
        } else {
            console.log('Data saved successfully:', result);
            res.json({ message: 'Data saved!', id: result.insertId });
        }
    });
});

// Add this endpoint after other endpoints:
app.get('/api/report', async (req, res) => {
    const { start, end } = req.query;
    if (!start || !end) {
        return res.status(400).send('Start and end dates are required');
    }
    const sql = 'SELECT * FROM devices WHERE DATE(created_at) BETWEEN ? AND ?';
    db.query(sql, [start, end], async (err, results) => {
        if (err) {
            console.error('Report fetch error:', err);
            return res.status(500).send('Database error');
        }
        // Helper functions for formatting
        function formatDate(dateString) {
            if (!dateString) return '';
            const d = new Date(dateString);
            if (isNaN(d)) return dateString;
            return d.toISOString().slice(0, 10);
        }
        function formatDateTimeIST(dateString) {
            if (!dateString) return '';
            const d = new Date(dateString);
            if (isNaN(d)) return dateString;
            // Format: YYYY-MM-DD HH:mm (no timezone conversion)
            const yyyy = d.getFullYear();
            const mm = String(d.getMonth() + 1).padStart(2, '0');
            const dd = String(d.getDate()).padStart(2, '0');
            const hh = String(d.getHours()).padStart(2, '0');
            const min = String(d.getMinutes()).padStart(2, '0');
            return `${yyyy}-${mm}-${dd} ${hh}:${min}`;
        }
        // Create Excel workbook
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('Equipment Report');
        worksheet.columns = [
            { header: 'Institute/Department', key: 'institute_department', width: 25 },
            { header: 'Location', key: 'location', width: 15 },
            { header: 'Type', key: 'type', width: 15 },
            { header: 'Room No', key: 'room_no', width: 10 },
            { header: 'Serial No', key: 'serial_no', width: 20 },
            { header: 'Model', key: 'model', width: 15 },
            { header: 'Brand Name', key: 'brand_name', width: 15 },
            { header: 'Product Name', key: 'product_name', width: 20 },
            { header: 'Quantity', key: 'quantity', width: 10 },
            { header: 'Year of Procurement', key: 'year_of_procurement', width: 15 },
            { header: 'Warranty Date', key: 'warranty_date', width: 15 },
            { header: 'PO Number', key: 'po_number', width: 15 },
            { header: 'Installation Date', key: 'installation_date', width: 15 },
            { header: 'Cost', key: 'cost', width: 10 },
            { header: 'Order Date', key: 'order_date', width: 15 },
            { header: 'Invoice Date', key: 'invoice_date', width: 15 },
            { header: 'Remarks', key: 'remarks', width: 30 },
            { header: 'Created At', key: 'created_at', width: 20 }
        ];
        results.forEach(row => {
            worksheet.addRow({
                institute_department: row.institute_department || '',
                location: row.location || '',
                type: row.type || '',
                room_no: row.room_no || '',
                serial_no: row.serial_no || '',
                model: row.model || '',
                brand_name: row.brand_name || '',
                product_name: row.product_name || '',
                quantity: row.quantity || '',
                year_of_procurement: row.year_of_procurement || '',
                warranty_date: formatDate(row.warranty_date) + '',
                po_number: row.po_number || '',
                installation_date: formatDate(row.installation_date) + '',
                cost: row.cost || '',
                order_date: formatDate(row.order_date) + '',
                invoice_date: formatDate(row.invoice_date) + '',
                remarks: row.remarks || '',
                created_at: formatDateTimeIST(row.created_at) + ''
            });
        });
        // Set column formats to text
        worksheet.getColumn('warranty_date').numFmt = '@';
        worksheet.getColumn('order_date').numFmt = '@';
        worksheet.getColumn('invoice_date').numFmt = '@';
        worksheet.getColumn('installation_date').numFmt = '@';
        worksheet.getColumn('created_at').numFmt = '@';
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=audio_report.xlsx');
        await workbook.xlsx.write(res);
        res.end();
    });
});

// Report endpoint
app.get('/api/devices/report', (req, res) => {
    const { startDate, endDate } = req.query;
    
    if (!startDate || !endDate) {
        return res.status(400).json({ error: 'Start date and end date are required' });
    }

    const query = `
        SELECT * FROM devices 
        WHERE created_at BETWEEN ? AND ?
        ORDER BY created_at DESC
    `;

    db.query(query, [startDate, endDate], (err, results) => {
        if (err) {
            console.error('Error fetching report data:', err);
            return res.status(500).json({ error: 'Error generating report' });
        }
        res.json(results);
    });
});

app.listen(3001, () => console.log('Server running on port 3001')); 