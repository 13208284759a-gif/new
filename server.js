const http = require("http");
const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");

const HOST = "127.0.0.1";
const PORT = 3210;
const ROOT_DIR = __dirname;

const SUMMARY_SHEET = "创新药销售招聘汇总";
const MANAGEMENT_SHEET = "创新药销售管理岗";
const ROSTER_SHEET = "花名册表";
const SPECIALIST_SHEET = "专员";

const VALID_REGIONS = new Set(["北区", "东一区", "东二区", "南区", "西区"]);

const contentTypes = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
};

http
  .createServer((request, response) => {
    const requestUrl = new URL(request.url, `http://${request.headers.host}`);

    if (requestUrl.pathname === "/api/dashboard-data") {
      handleDashboardData(response);
      return;
    }

    serveStaticFile(requestUrl.pathname, response);
  })
  .listen(PORT, HOST, () => {
    console.log(`Dashboard server running at http://${HOST}:${PORT}`);
  })
  .on("error", (error) => {
    if (error.code === "EADDRINUSE") {
      console.error(`Port ${PORT} is already in use. Please close the existing server or change the port.`);
      process.exit(1);
    }

    throw error;
  });

function handleDashboardData(response) {
  try {
    const workbookFile = findWorkbookFile();
    const workbook = XLSX.readFile(workbookFile.fullPath, { cellDates: false });

    const summary = parseSummarySheet(workbook.Sheets[SUMMARY_SHEET]);
    const positions = parseManagementSheet(workbook.Sheets[MANAGEMENT_SHEET]);
    const roster = parseRosterSheet(workbook.Sheets[ROSTER_SHEET]);
    const specialists = parseSpecialistSheet(workbook.Sheets[SPECIALIST_SHEET]);

    writeJson(response, 200, {
      meta: {
        sourceFile: workbookFile.name,
        sourceUpdatedAt: workbookFile.updatedAt,
        generatedAt: new Date().toISOString()
      },
      summary,
      positions,
      roster,
      specialists
    });
  } catch (error) {
    writeJson(response, 500, {
      error: error.message
    });
  }
}

function serveStaticFile(requestPath, response) {
  const safePath = requestPath === "/" ? "/index.html" : requestPath;
  const normalizedPath = path.normalize(safePath).replace(/^([.][.][/\\])+/, "");
  const fullPath = path.join(ROOT_DIR, normalizedPath);

  if (!fullPath.startsWith(ROOT_DIR)) {
    response.writeHead(403);
    response.end("Forbidden");
    return;
  }

  fs.readFile(fullPath, (error, data) => {
    if (error) {
      response.writeHead(error.code === "ENOENT" ? 404 : 500);
      response.end(error.code === "ENOENT" ? "Not Found" : "Internal Server Error");
      return;
    }

    response.writeHead(200, {
      "Content-Type": contentTypes[path.extname(fullPath).toLowerCase()] || "application/octet-stream"
    });
    response.end(data);
  });
}

function writeJson(response, statusCode, payload) {
  response.writeHead(statusCode, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });
  response.end(JSON.stringify(payload));
}

function findWorkbookFile() {
  const candidates = fs
    .readdirSync(ROOT_DIR)
    .filter((name) => name.toLowerCase().endsWith(".xlsx"))
    .filter((name) => !name.startsWith("~$"))
    .filter((name) => name.includes("招聘汇报表格汇总"))
    .map((name) => {
      const fullPath = path.join(ROOT_DIR, name);
      const stats = fs.statSync(fullPath);
      return {
        name,
        fullPath,
        updatedAt: stats.mtime.toISOString(),
        mtimeMs: stats.mtimeMs
      };
    })
    .sort((left, right) => right.mtimeMs - left.mtimeMs);

  if (!candidates.length) {
    throw new Error("未找到招聘汇报表格汇总的 Excel 文件。");
  }

  return candidates[0];
}

function parseSummarySheet(sheet) {
  if (!sheet) {
    throw new Error(`缺少工作表：${SUMMARY_SHEET}`);
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null
  });

  const regionRows = rows.slice(3).filter((row) => VALID_REGIONS.has(toText(row[0])));
  const summary = {};

  for (const row of regionRows) {
    const regionName = toText(row[0]);
    summary[regionName] = {
      headcount: toNumber(row[1]),
      active: toNumber(row[2]),
      incoming: toNumber(row[3]),
      vacant: toNumber(row[4]),
      regionalManager: {
        planned: toNumber(row[11]),
        active: toNumber(row[12]),
        incoming: toNumber(row[13]),
        vacant: toNumber(row[14])
      },
      districtManager: {
        planned: toNumber(row[16]),
        active: toNumber(row[17]),
        incoming: toNumber(row[18]),
        vacant: toNumber(row[19])
      }
    };
  }

  return summary;
}

function parseManagementSheet(sheet) {
  if (!sheet) {
    throw new Error(`缺少工作表：${MANAGEMENT_SHEET}`);
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null
  });

  const headers = rows[1].map((value) => toText(value));
  const headerIndex = Object.fromEntries(headers.map((header, index) => [header, index]));
  const dataRows = rows.slice(2).filter((row) => row.some((value) => value !== null && value !== ""));

  return dataRows
    .map((row) => ({
      id: toNumber(row[headerIndex["序号"]]),
      department: toText(row[headerIndex["部门"]]),
      level: normalizeLevel(toText(row[headerIndex["岗位职级"]])),
      title: toText(row[headerIndex["岗位"]]),
      status: normalizeStatus(toText(row[headerIndex["岗位状态"]])),
      region: toText(row[headerIndex["区域"]]),
      location: toText(row[headerIndex["工作地"]]),
      owner: toText(row[headerIndex["招聘负责人"]]),
      name: toText(row[headerIndex["姓名"]]),
      onboardDate: toDateString(row[headerIndex["入职时间"]]),
      progress: toText(row[headerIndex["招聘进展（4.6-4.10）"]]),
      channel: toText(row[headerIndex["招聘渠道"]]),
      remark: toText(row[headerIndex["备注"]])
    }))
    .filter((row) => row.department === "创新药销售部")
    .filter((row) => row.level === "大区经理" || row.level === "地区经理");
}

function parseRosterSheet(sheet) {
  if (!sheet) {
    return {
      regionalManagers: [],
      districtManagers: []
    };
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null
  });

  const headers = rows[2].map((value) => toText(value));
  const headerIndex = Object.fromEntries(headers.map((header, index) => [header, index]));
  const dataRows = rows.slice(3).filter((row) => VALID_REGIONS.has(toText(row[headerIndex["区域"]])));
  const managerMap = new Map();
  const districtManagerMap = new Map();

  for (const row of dataRows) {
    const topRegion = toText(row[headerIndex["区域"]]);
    const areaName = toText(row[headerIndex["大区"]]);
    const rawManagerName = toText(row[headerIndex["大区经理"]]);
    const territory = toText(row[headerIndex["地区"]]);
    const rawDistrictManagerName = toText(row[headerIndex["地区经理"]]);

    if (!topRegion || !areaName) {
      continue;
    }

    const mapKey = `${topRegion}__${areaName}__${rawManagerName}`;
    if (!managerMap.has(mapKey)) {
      managerMap.set(mapKey, {
        topRegion,
        areaName,
        managerName: normalizeRosterName(rawManagerName),
        rawManagerName,
        level: "大区经理",
        territories: [],
        isVacant: rawManagerName.includes("待招")
      });
    }

    const manager = managerMap.get(mapKey);
    if (territory && !manager.territories.includes(territory)) {
      manager.territories.push(territory);
    }

    if (territory) {
      const districtKey = `${topRegion}__${areaName}__${territory}__${rawDistrictManagerName}`;
      if (!districtManagerMap.has(districtKey)) {
        districtManagerMap.set(districtKey, {
          topRegion,
          areaName,
          title: territory,
          managerName: normalizeRosterName(rawDistrictManagerName),
          rawManagerName: rawDistrictManagerName,
          level: "地区经理",
          territories: [territory],
          isVacant: rawDistrictManagerName.includes("待招")
        });
      }
    }
  }

  return {
    regionalManagers: Array.from(managerMap.values()).sort((left, right) => {
      if (left.topRegion !== right.topRegion) {
        return left.topRegion.localeCompare(right.topRegion, "zh-CN");
      }
      return left.areaName.localeCompare(right.areaName, "zh-CN");
    }),
    districtManagers: Array.from(districtManagerMap.values()).sort((left, right) => {
      if (left.topRegion !== right.topRegion) {
        return left.topRegion.localeCompare(right.topRegion, "zh-CN");
      }
      if (left.areaName !== right.areaName) {
        return left.areaName.localeCompare(right.areaName, "zh-CN");
      }
      return left.title.localeCompare(right.title, "zh-CN");
    })
  };
}

function parseSpecialistSheet(sheet) {
  if (!sheet) {
    return [];
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: null
  });

  if (rows.length < 3) {
    return [];
  }

  const headers = rows[1].map((value) => toText(value));
  const headerIndex = Object.fromEntries(headers.map((header, index) => [header, index]));
  const requiredHeaders = ["区域", "大区", "地区", "地区经理", "专员", "医院"];

  if (requiredHeaders.some((header) => headerIndex[header] === undefined)) {
    return [];
  }

  const districtMap = new Map();
  const dataRows = rows.slice(2).filter((row) => row.some((value) => value !== null && value !== ""));

  for (const row of dataRows) {
    const topRegion = toText(row[headerIndex["区域"]]);
    const areaName = toText(row[headerIndex["大区"]]);
    const territory = toText(row[headerIndex["地区"]]);
    const rawDistrictManagerName = toText(row[headerIndex["地区经理"]]);
    const rawSpecialistName = toText(row[headerIndex["专员"]]);
    const hospital = toText(row[headerIndex["医院"]]);

    if (!VALID_REGIONS.has(topRegion) || !areaName || !territory) {
      continue;
    }

    const districtKey = `${topRegion}__${areaName}__${territory}__${rawDistrictManagerName}`;
    if (!districtMap.has(districtKey)) {
      districtMap.set(districtKey, {
        key: districtKey,
        topRegion,
        areaName,
        territory,
        managerName: normalizeRosterName(rawDistrictManagerName),
        rawManagerName: rawDistrictManagerName,
        isVacant: rawDistrictManagerName.includes("待招"),
        specialists: new Map()
      });
    }

    const districtEntry = districtMap.get(districtKey);
    const specialistName = normalizeRosterName(rawSpecialistName);
    const specialistKey = rawSpecialistName || "待招";

    if (!districtEntry.specialists.has(specialistKey)) {
      districtEntry.specialists.set(specialistKey, {
        name: specialistName,
        rawName: rawSpecialistName,
        isVacant: !rawSpecialistName || rawSpecialistName.includes("待招"),
        hospitals: new Set()
      });
    }

    if (hospital) {
      districtEntry.specialists.get(specialistKey).hospitals.add(hospital);
    }
  }

  return Array.from(districtMap.values())
    .map((item) => ({
      key: item.key,
      topRegion: item.topRegion,
      areaName: item.areaName,
      territory: item.territory,
      managerName: item.managerName,
      rawManagerName: item.rawManagerName,
      isVacant: item.isVacant,
      specialists: Array.from(item.specialists.values())
        .map((specialist) => ({
          name: specialist.name,
          rawName: specialist.rawName,
          isVacant: specialist.isVacant,
          hospitals: Array.from(specialist.hospitals).sort((left, right) => left.localeCompare(right, "zh-CN"))
        }))
        .sort((left, right) => left.name.localeCompare(right.name, "zh-CN"))
    }))
    .sort((left, right) => {
      if (left.topRegion !== right.topRegion) {
        return left.topRegion.localeCompare(right.topRegion, "zh-CN");
      }
      if (left.areaName !== right.areaName) {
        return left.areaName.localeCompare(right.areaName, "zh-CN");
      }
      return left.territory.localeCompare(right.territory, "zh-CN");
    });
}

function normalizeLevel(value) {
  if (value.includes("大区经理")) {
    return "大区经理";
  }
  if (value.includes("地区经理")) {
    return "地区经理";
  }
  return value;
}

function normalizeStatus(value) {
  const map = {
    已完成: "已完成",
    待入职: "待入职",
    Offer中: "Offer中",
    面试中: "面试中",
    简历搜寻中: "简历搜寻中",
    暂缓: "暂缓"
  };
  return map[value] || value || "未知";
}

function normalizeRosterName(value) {
  if (!value) {
    return "待招";
  }
  if (value.includes("待招")) {
    return "待招";
  }
  return value;
}

function toNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }
  if (typeof value === "string" && value.trim()) {
    const parsed = Number(value);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function toText(value) {
  if (value === null || value === undefined) {
    return "";
  }
  return String(value).trim();
}

function toDateString(value) {
  if (!value) {
    return "";
  }

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (!parsed) {
      return "";
    }
    const year = String(parsed.y);
    const month = String(parsed.m).padStart(2, "0");
    const day = String(parsed.d).padStart(2, "0");
    return `${year}-${month}-${day}`;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const year = value.getFullYear();
    const month = String(value.getMonth() + 1).padStart(2, "0");
    const day = String(value.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
  }

  const text = toText(value);
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    return text;
  }

  return "";
}
