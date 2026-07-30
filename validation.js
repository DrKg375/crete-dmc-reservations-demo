function validateData(data) {
  const errors = [];
  if (!data) {
    errors.push("Data is empty or null.");
    return { valid: false, errors };
  }

  const requiredArrays = ['directory', 'hotels', 'stopSales', 'exclusivities', 'operators', 'flights', 'contacts'];
  for (const arrName of requiredArrays) {
    if (!Array.isArray(data[arrName])) {
      errors.push(`Top-level property '${arrName}' must be an array.`);
    }
  }
  if (errors.length > 0) return { valid: false, errors };

  const dirIds = new Set();
  data.directory.forEach((d, idx) => {
    if (!d.id) {
      errors.push(`Directory entry at index ${idx} is missing an 'id'.`);
    } else {
      if (dirIds.has(d.id)) {
        errors.push(`Duplicate directory ID: '${d.id}'.`);
      }
      dirIds.add(d.id);
    }
    if (!d.name) {
      errors.push(`Directory entry '${d.id || idx}' is missing a 'name'.`);
    }
  });

  const opIds = new Set();
  data.operators.forEach((op, idx) => {
    if (!op.id) {
      errors.push(`Operator entry at index ${idx} is missing an 'id'.`);
    } else {
      if (opIds.has(op.id)) {
        errors.push(`Duplicate operator ID: '${op.id}'.`);
      }
      opIds.add(op.id);
    }
    if (!op.name) {
      errors.push(`Operator '${op.id || idx}' is missing a 'name'.`);
    }
  });

  const checkHotelId = (id, context) => {
    if (!id) {
      errors.push(`${context} is missing a 'hotelId'.`);
    } else if (!dirIds.has(id)) {
      errors.push(`${context} references 'hotelId' '${id}' which does not exist in directory.`);
    }
  };

  const checkOpId = (id, context) => {
    if (id && !opIds.has(id)) {
      errors.push(`${context} references 'operatorId' '${id}' which does not exist in operators.`);
    }
  };

  data.hotels.forEach((h, idx) => {
    const context = `Allotment hotel at index ${idx} (${h.hotelId || 'unknown'})`;
    checkHotelId(h.hotelId, context);
    if (!Array.isArray(h.rooms)) {
      errors.push(`${context} 'rooms' must be an array.`);
    } else {
      h.rooms.forEach((r, rIdx) => {
        const rContext = `${context} room at index ${rIdx} (${r.type || 'unknown'})`;
        if (!r.type) errors.push(`${rContext} is missing 'type'.`);
        if (typeof r.count !== 'number' || r.count < 0) {
          errors.push(`${rContext} 'count' must be a non-negative number.`);
        }
        if (typeof r.remaining !== 'number' || r.remaining < 0) {
          errors.push(`${rContext} 'remaining' must be a non-negative number.`);
        }
        if (r.byOp && typeof r.byOp === 'object') {
          Object.keys(r.byOp).forEach(opId => {
            checkOpId(opId, `${rContext} byOp`);
            if (typeof r.byOp[opId] !== 'number' || r.byOp[opId] < 0) {
              errors.push(`${rContext} byOp['${opId}'] must be a non-negative number.`);
            }
          });
        } else {
          errors.push(`${rContext} is missing or has invalid 'byOp' object.`);
        }
      });
    }
  });

  data.stopSales.forEach((s, idx) => {
    const context = `StopSale at index ${idx}`;
    if (!s.hotelId && !s.room && !s.remarks) return; // skip empty rows
    checkHotelId(s.hotelId, context);
  });

  data.exclusivities.forEach((e, idx) => {
    const context = `Exclusivity at index ${idx}`;
    checkHotelId(e.hotelId, context);
    checkOpId(e.operatorId, `${context} operator`);
  });

  data.flights.forEach((f, idx) => {
    const context = `Flight at index ${idx}`;
    checkOpId(f.operatorId, context);
  });

  return {
    valid: errors.length === 0,
    errors
  };
}

if (typeof module !== 'undefined' && typeof module.exports !== 'undefined') {
  module.exports = { validateData };
}
