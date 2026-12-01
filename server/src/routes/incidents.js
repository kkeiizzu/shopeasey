const express = require('express');
const router = express.Router();
const db = require('../config/db');

const ALLOWED_STATUSES = ['Pending', 'Verified', 'Dispatched', 'Resolved'];

function requireAdmin(req, res, next) {
  const role = String(req.headers['x-user-role'] || 'official').toLowerCase();
  if (role !== 'admin') {
    return res.status(403).json({
      success: false,
      message: 'Access denied. Only BHERT Nurse Admins can create, edit, or delete logs.'
    });
  }
  next();
}

// READ: activity log feed derived from incident records
router.get('/activity', async (req, res) => {
  try {
    const [rows] = await db.execute(
      `SELECT id, incident_code, incident_type, location, status,
              ambulance_unit, deployed_personnel, reported_by,
              created_at, updated_at
       FROM incidents
       ORDER BY updated_at DESC, id DESC
       LIMIT 25`
    );

    const activities = rows.map(item => ({
      id: item.id,
      incident_code: item.incident_code,
      action:
        item.status === 'Resolved'
          ? `Resolved incident (${item.incident_type})`
          : item.status === 'Dispatched'
          ? `Dispatched ${item.ambulance_unit || 'ambulance'} for ${item.incident_type}`
          : item.status === 'Verified'
          ? `Verified incident (${item.incident_type})`
          : `Logged pending incident (${item.incident_type})`,
      actor: item.deployed_personnel || item.reported_by,
      location: item.location,
      status: item.status,
      timestamp: item.updated_at || item.created_at
    }));

    res.json({ success: true, activities });
  } catch (error) {
    console.error(error);
    res.status(500).json({ success: false, message: 'Failed to load activity log.' });
  }
});

// READ: list/search incidents
router.get('/', async (req, res) => {
  try {
    const search = String(req.query.search || '').trim();
    const status = String(req.query.status || '').trim();

    let sql = 'SELECT * FROM incidents WHERE 1=1';
    const params = [];

    if (search) {
      sql += ` AND (
        incident_code LIKE ?
        OR incident_type LIKE ?
        OR location LIKE ?
        OR ambulance_unit LIKE ?
        OR deployed_personnel LIKE ?
        OR reported_by LIKE ?
      )`;
      const likeTerm = `%${search}%`;
      params.push(likeTerm, likeTerm, likeTerm, likeTerm, likeTerm, likeTerm);
    }

    if (status && status !== 'All') {
      sql += ' AND status = ?';
      params.push(status);
    }

    sql += ' ORDER BY id DESC';

    const [incidents] = await db.execute(sql, params);
    res.json({ success: true, incidents });
  } catch (error) {
    console.error(error);
    res.status(500).json({ success: false, message: 'Failed to retrieve incident logs.' });
  }
});

// READ: single incident
router.get('/:id', async (req, res) => {
  try {
    const [rows] = await db.execute('SELECT * FROM incidents WHERE id = ?', [req.params.id]);
    if (!rows.length) {
      return res.status(404).json({ success: false, message: 'Incident record not found.' });
    }
    res.json({ success: true, incident: rows[0] });
  } catch (error) {
    console.error(error);
    res.status(500).json({ success: false, message: 'Failed to retrieve incident record.' });
  }
});

// CREATE (Admin only)
router.post('/', requireAdmin, async (req, res) => {
  try {
    const {
      incident_code,
      incident_type,
      location,
      status = 'Pending',
      ambulance_unit,
      trip_notes,
      deployed_personnel,
      post_incident_action,
      reported_by
    } = req.body;

    if (
      typeof incident_code !== 'string' || !incident_code.trim() ||
      typeof incident_type !== 'string' || !incident_type.trim() ||
      typeof location !== 'string' || !location.trim() ||
      typeof reported_by !== 'string' || !reported_by.trim()
    ) {
      return res.status(400).json({
        success: false,
        message: 'Incident code, type, location, and reporter are required.'
      });
    }

    const safeStatus = ALLOWED_STATUSES.includes(status) ? status : 'Pending';

    const [result] = await db.execute(
      `INSERT INTO incidents (
        incident_code, incident_type, location, status,
        ambulance_unit, trip_notes, deployed_personnel,
        post_incident_action, reported_by
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [
        incident_code.trim(),
        incident_type.trim(),
        location.trim(),
        safeStatus,
        ambulance_unit?.trim() || null,
        trip_notes?.trim() || null,
        deployed_personnel?.trim() || null,
        post_incident_action?.trim() || null,
        reported_by.trim()
      ]
    );

    res.status(201).json({
      success: true,
      message: 'Incident log created successfully.',
      id: result.insertId
    });
  } catch (error) {
    console.error(error);
    if (error.code === 'ER_DUP_ENTRY') {
      return res.status(409).json({ success: false, message: 'Incident code already exists.' });
    }
    res.status(500).json({ success: false, message: 'Failed to create incident log.' });
  }
});

// UPDATE (Admin only)
router.put('/:id', requireAdmin, async (req, res) => {
  try {
    const {
      incident_code,
      incident_type,
      location,
      status = 'Pending',
      ambulance_unit,
      trip_notes,
      deployed_personnel,
      post_incident_action,
      reported_by
    } = req.body;

    if (
      typeof incident_code !== 'string' || !incident_code.trim() ||
      typeof incident_type !== 'string' || !incident_type.trim() ||
      typeof location !== 'string' || !location.trim() ||
      typeof reported_by !== 'string' || !reported_by.trim()
    ) {
      return res.status(400).json({
        success: false,
        message: 'Incident code, type, location, and reporter are required.'
      });
    }

    const safeStatus = ALLOWED_STATUSES.includes(status) ? status : 'Pending';

    const [result] = await db.execute(
      `UPDATE incidents SET
        incident_code = ?,
        incident_type = ?,
        location = ?,
        status = ?,
        ambulance_unit = ?,
        trip_notes = ?,
        deployed_personnel = ?,
        post_incident_action = ?,
        reported_by = ?
      WHERE id = ?`,
      [
        incident_code.trim(),
        incident_type.trim(),
        location.trim(),
        safeStatus,
        ambulance_unit?.trim() || null,
        trip_notes?.trim() || null,
        deployed_personnel?.trim() || null,
        post_incident_action?.trim() || null,
        reported_by.trim(),
        req.params.id
      ]
    );

    if (result.affectedRows === 0) {
      return res.status(404).json({ success: false, message: 'Incident record not found.' });
    }

    res.json({ success: true, message: 'Incident log updated successfully.' });
  } catch (error) {
    console.error(error);
    if (error.code === 'ER_DUP_ENTRY') {
      return res.status(409).json({ success: false, message: 'Incident code already exists.' });
    }
    res.status(500).json({ success: false, message: 'Failed to update incident log.' });
  }
});

// DELETE (Admin only)
router.delete('/:id', requireAdmin, async (req, res) => {
  try {
    const [result] = await db.execute('DELETE FROM incidents WHERE id = ?', [req.params.id]);
    if (result.affectedRows === 0) {
      return res.status(404).json({ success: false, message: 'Incident record not found.' });
    }
    res.json({ success: true, message: 'Incident log deleted successfully.' });
  } catch (error) {
    console.error(error);
    res.status(500).json({ success: false, message: 'Failed to delete incident log.' });
  }
});

module.exports = router;