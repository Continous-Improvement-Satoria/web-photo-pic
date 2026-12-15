/* ================================================================
   CETAK BARCODE ZONA - SERVICE (modul terpisah)
   Tidak mengubah fungsi modul lain. Memakai helper global yang ada
   (getMasterData, getLatestPics_) tanpa menduplikasi logika data.
   ================================================================ */

function bcGetWebAppUrl() {
  try {
    return String(ScriptApp.getService().getUrl() || '');
  } catch (e) {
    return '';
  }
}

function bcGetBarcodeData() {
  const md = getMasterData();
  const plantName = {};
  md.plants.forEach(p => plantName[p.id] = p.name);
  const areaById = {};
  md.areas.forEach(a => areaById[a.id] = a);

  const stat = {};
  if (typeof getLatestPics_ === 'function') {
    getLatestPics_().forEach(p => {
      const s = stat[p.zoneId] || (stat[p.zoneId] = { count: 0 });
      s.count++;
    });
  }

  const zones = md.zones.filter(z => areaById[z.areaId]).map(z => {
    const a = areaById[z.areaId];
    const zoneLayoutUrl = String(z.layoutUrl || '').trim();
    const areaLayoutUrl = String(a.layoutUrl || '').trim();
    return {
      zoneId: z.id,
      zoneName: z.name,
      areaId: a.id,
      areaName: a.name,
      plantId: a.groupId,
      plantName: plantName[a.groupId] || a.groupId,
      zoneLayoutUrl: zoneLayoutUrl,
      areaLayoutUrl: areaLayoutUrl,
      layoutUrl: zoneLayoutUrl || areaLayoutUrl,
      count: (stat[z.id] || { count: 0 }).count
    };
  }).sort((x, y) => (x.plantId + x.areaId + x.zoneId)
    .localeCompare(y.plantId + y.areaId + y.zoneId));

  return { webAppUrl: bcGetWebAppUrl(), zones: zones };
}

function bcGetZoneInfo(zoneId) {
  const id = String(zoneId || '').trim();
  const md = getMasterData();
  const z = md.zones.filter(item => item.id === id)[0];
  if (!z) throw new Error('Zona tidak ditemukan: ' + id);

  const a = md.areas.filter(item => item.id === z.areaId)[0] || {};
  const plant = md.plants.filter(item => item.id === a.groupId)[0] || {};

  const pics = (typeof getLatestPics_ === 'function' ? getLatestPics_() : [])
    .filter(p => p.zoneId === id)
    .map(p => ({ name: p.name, nik: p.nik, dept: p.dept, grup: p.grup }))
    .sort((x, y) => String(x.name).localeCompare(String(y.name)));

  const zoneLayoutUrl = String(z.layoutUrl || '').trim();
  const areaLayoutUrl = String(a.layoutUrl || '').trim();

  return {
    info: {
      zoneId: z.id,
      zoneName: z.name,
      areaId: a.id || z.areaId,
      areaName: a.name || '',
      plantId: a.groupId || '',
      plantName: plant.name || a.groupId || '',
      zoneLayoutUrl: zoneLayoutUrl,
      areaLayoutUrl: areaLayoutUrl,
      layoutUrl: zoneLayoutUrl || areaLayoutUrl
    },
    pics: pics
  };
}
