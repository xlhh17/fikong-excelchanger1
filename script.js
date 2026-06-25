const sourceBtn = document.querySelector("#sourceBtn");
const templateBtn = document.querySelector("#templateBtn");
const downloadBtn = document.querySelector("#downloadBtn");
const sourceInput = document.querySelector("#sourceInput");
const templateInput = document.querySelector("#templateInput");
const sourceInfo = document.querySelector("#sourceInfo");
const templateInfo = document.querySelector("#templateInfo");
const resultInfo = document.querySelector("#resultInfo");
const readyState = document.querySelector("#readyState");
const mappingBody = document.querySelector("#mappingBody");
const summaryText = document.querySelector("#summaryText");
const dropZone = document.querySelector("#dropZone");

let sourceFiles = [];
let templateFile = null;
let convertedResults = [];

if (!window.XLSX) {
  readyState.textContent = "依赖缺失";
  resultInfo.textContent = "未加载 SheetJS，请确认 xlsx.full.min.js 与页面在同一目录。";
  sourceBtn.disabled = true;
  templateBtn.disabled = true;
}

const aliases = {
  "序号": ["序号", "编号", "no", "index"],
  "图片": ["图片", "图", "image", "photo"],
  "型号": ["型号", "款号", "货号", "产品型号", "sku", "model"],
  "快查型号": ["快查型号", "型号", "款号", "货号", "sku", "model"],
  "产品名称": ["产品名称", "商品名称", "品名", "名称", "产品", "系列"],
  "品牌": ["品牌", "牌子", "brand"],
  "二级品类": ["二级品类", "品类", "大类", "类目"],
  "三级品类": ["三级品类", "品类", "小类", "产品名称", "系列"],
  "备货商谈价": ["备货商谈价", "商谈价", "出货价", "代发价", "供货价", "成本价"],
  "前期进货价": ["前期进货价", "进货价", "出货价", "代发价", "供货价"],
  "进货价": ["进货价", "出货价", "代发价", "供货价", "成本价"],
  "零售价": ["零售价", "京东价", "市场价", "销售价", "吊牌价"],
  "新活动价": ["新活动价", "活动价", "日常价", "促销价", "优惠价"],
  "链接": ["链接", "京东链接", "商品链接", "网址", "url", "link"],
  "条码": ["条码", "69码", "编码", "barcode", "ean"],
  "供货状态": ["供货状态", "状态", "库存状态"]
};

const FALLBACK_HEADERS = [
  "序号", "图片", "型号", "快查型号", "产品名称", "品牌", "二级品类", "三级品类",
  "备货\n商谈价", "前期进货价", "进货价", "零售价", "新活动价", "链接",
  "投标价", "集采价/\n项目", "代发价", "毛重", "箱规", "报价更新时间", "合作\n等级",
  "供货状态", "备注", "代发运费", "69码", "销量", "推荐理由", "折扣率", "", "",
  "毛利率", "投标价", "销售折扣", "check", "毛利率", "集采价/项目价", "销售折扣",
  "check", "毛利率", "一件代发", "销售折扣", "check"
];

sourceBtn.addEventListener("click", () => sourceInput.click());
templateBtn.addEventListener("click", () => templateInput.click());
downloadBtn.addEventListener("click", downloadConvertedFile);

sourceInput.addEventListener("change", async (event) => {
  sourceFiles = [...event.target.files].filter(isXlsx);
  sourceInfo.textContent = sourceFiles.length
    ? sourceFiles.length === 1
      ? `已选择原始表格：${sourceFiles[0].name}`
      : `已选择 ${sourceFiles.length} 个原始表格，将分别转换`
    : "未选择有效 .xlsx 原始表格";
  await convertIfReady();
});

templateInput.addEventListener("change", async (event) => {
  templateFile = [...event.target.files].find(isXlsx) || null;
  templateInfo.textContent = templateFile ? `已选择模板：${templateFile.name}` : "未选择有效 .xlsx 模板";
  await convertIfReady();
});

["dragenter", "dragover"].forEach((name) => {
  dropZone.addEventListener(name, (event) => {
    event.preventDefault();
    dropZone.classList.add("dragging");
  });
});

["dragleave", "drop"].forEach((name) => {
  dropZone.addEventListener(name, (event) => {
    event.preventDefault();
    dropZone.classList.remove("dragging");
  });
});

dropZone.addEventListener("drop", async (event) => {
  const files = [...event.dataTransfer.files].filter(isXlsx);
  if (!files.length) return;
  if (!templateFile && files.length === 1) {
    templateFile = files[0];
    templateInfo.textContent = `已选择模板：${templateFile.name}`;
  } else {
    sourceFiles = files.filter((file) => file !== templateFile);
    sourceInfo.textContent = sourceFiles.length === 1
      ? `已选择原始表格：${sourceFiles[0].name}`
      : `已选择 ${sourceFiles.length} 个原始表格，将分别转换`;
  }
  await convertIfReady();
});

function isXlsx(file) {
  return file && /\.xlsx$/i.test(file.name);
}

async function convertIfReady() {
  if (!window.XLSX) {
    resultInfo.textContent = "未加载 SheetJS，无法解析 .xlsx 文件。";
    return;
  }

  downloadBtn.disabled = true;
  convertedResults = [];

  if (!sourceFiles.length || !templateFile) {
    readyState.textContent = "等待上传";
    resultInfo.textContent = "等待转换";
    return;
  }

  try {
    readyState.textContent = "转换中";
    resultInfo.textContent = "正在解析表格并匹配字段...";

    const template = await parseWorkbookFile(templateFile, "template");
    const summaries = [];
    let previewPlan = null;

    for (const file of sourceFiles) {
      const source = await parseWorkbookFile(file, "source");
      const sourceRows = source.rows.map((row) => ({ ...row, __sourceMeta: source.meta }));
      const aggregatedRows = aggregateRows(sourceRows, template);
      const plan = createMappingPlan(template, [source]);
      const workbook = buildWorkbook(template, aggregatedRows, plan);
      const fileName = makeOutputName(file.name);

      convertedResults.push({ workbook, fileName, sourceName: file.name, rawCount: sourceRows.length, rowCount: aggregatedRows.length });
      summaries.push(`${file.name}：${sourceRows.length} 条 SKU → ${aggregatedRows.length} 行`);
      previewPlan ||= plan;
    }

    const totalRaw = convertedResults.reduce((sum, item) => sum + item.rawCount, 0);
    const totalRows = convertedResults.reduce((sum, item) => sum + item.rowCount, 0);
    renderMapping(previewPlan || [], totalRows, totalRaw, summaries);
    markDone();
    downloadBtn.disabled = false;
    readyState.textContent = "可下载";
    resultInfo.textContent = sourceFiles.length === 1
      ? `转换完成：${summaries[0]}`
      : `转换完成：${sourceFiles.length} 个文件已分别生成`;
  } catch (error) {
    console.error(error);
    readyState.textContent = "转换失败";
    resultInfo.textContent = error.message || "转换失败，请检查文件格式";
    summaryText.textContent = "转换失败，请确认上传的是标准 .xlsx 文件。";
  }
}

async function parseWorkbookFile(file, role) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, {
    type: "array",
    cellDates: true,
    cellNF: true,
    cellStyles: true
  });
  const sheetName = chooseSheetName(workbook);
  const sheet = workbook.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: true,
    blankrows: false
  });
  const headerRowIndex = detectHeaderRow(matrix);
  const headers = (matrix[headerRowIndex] || []).map((value, index) => normalizeHeaderName(value) || `空列${index + 1}`);
  const rows = matrix.slice(headerRowIndex + 1)
    .filter((row) => row.some(hasValue))
    .map((row) => rowToObject(headers, row));

  return {
    role,
    file,
    workbook,
    sheet,
    sheetName,
    matrix,
    headerRowIndex,
    headers,
    rows,
    meta: { fileName: file.name, sheetName }
  };
}

function chooseSheetName(workbook) {
  let best = workbook.SheetNames[0];
  let bestCount = -1;
  for (const name of workbook.SheetNames) {
    const range = XLSX.utils.decode_range(workbook.Sheets[name]["!ref"] || "A1:A1");
    const count = (range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1);
    if (count > bestCount) {
      best = name;
      bestCount = count;
    }
  }
  return best;
}

function detectHeaderRow(matrix) {
  let bestIndex = 0;
  let bestScore = -1;
  const limit = Math.min(matrix.length, 20);
  for (let r = 0; r < limit; r += 1) {
    const row = matrix[r] || [];
    const nonEmpty = row.filter(hasValue);
    const textCount = nonEmpty.filter((cell) => Number.isNaN(Number(cell)) || String(cell).length > 4).length;
    const nextRow = matrix[r + 1] || [];
    const nextValues = nextRow.filter(hasValue).length;
    const uniqueCount = new Set(nonEmpty.map((cell) => normalize(cell))).size;
    const score = textCount * 3 + uniqueCount + Math.min(nextValues, nonEmpty.length);
    if (score > bestScore) {
      bestScore = score;
      bestIndex = r;
    }
  }
  return bestIndex;
}

function rowToObject(headers, row) {
  const object = {};
  headers.forEach((header, index) => {
    if (header.startsWith("空列")) return;
    const key = object[header] === undefined ? header : `${header}_${index + 1}`;
    object[key] = row[index] ?? "";
  });
  return object;
}

function createMappingPlan(template, sources) {
  const sourceHeaders = [...new Set(sources.flatMap((source) => source.headers).filter((header) => !header.startsWith("空列")))];
  const sampleRows = template.rows.slice(0, 5);
  const outputHeaders = getOutputHeaders(template);

  return outputHeaders.map((targetHeader, index) => {
    const sampleValues = sampleRows.map((row) => row[targetHeader]).filter(hasValue);
    const constant = detectConstant(sampleValues);
    const match = findBestSourceHeader(targetHeader, sourceHeaders);
    const derived = derivedRuleName(targetHeader);

    if (match.score >= 0.62) {
      return { targetHeader, targetIndex: index, type: "source", sourceHeader: match.header, score: match.score };
    }
    if (derived) {
      return { targetHeader, targetIndex: index, type: "derived", rule: derived, score: 0.78 };
    }
    if (constant !== null) {
      return { targetHeader, targetIndex: index, type: "constant", value: constant, score: 0.7 };
    }
    if (match.score >= 0.38) {
      return { targetHeader, targetIndex: index, type: "source", sourceHeader: match.header, score: match.score };
    }
    return { targetHeader, targetIndex: index, type: "empty", score: 0 };
  });
}

function getOutputHeaders(template) {
  const length = Math.max(template.headers.length, FALLBACK_HEADERS.length);
  return Array.from({ length }, (_, index) => {
    const original = template.headers[index];
    if (original && !String(original).startsWith("空列")) return original;
    return FALLBACK_HEADERS[index] ?? "";
  });
}

function findBestSourceHeader(targetHeader, sourceHeaders) {
  let best = { header: "", score: 0 };
  for (const sourceHeader of sourceHeaders) {
    const score = headerSimilarity(targetHeader, sourceHeader);
    if (score > best.score) best = { header: sourceHeader, score };
  }
  return best;
}

function headerSimilarity(targetHeader, sourceHeader) {
  const target = normalize(targetHeader);
  const source = normalize(sourceHeader);
  if (!target || !source) return 0;
  if (target === source) return 1;

  const targetAlias = aliasTerms(targetHeader).map(normalize);
  const sourceAlias = aliasTerms(sourceHeader).map(normalize);
  if (targetAlias.includes(source) || sourceAlias.includes(target)) return 0.94;
  if (targetAlias.some((term) => sourceAlias.includes(term))) return 0.9;
  if (target.includes(source) || source.includes(target)) return 0.72;

  const targetChars = new Set([...target]);
  const sourceChars = new Set([...source]);
  const overlap = [...targetChars].filter((char) => sourceChars.has(char)).length;
  const union = new Set([...targetChars, ...sourceChars]).size || 1;
  return overlap / union;
}

function aliasTerms(header) {
  const clean = normalizeHeaderName(header);
  const direct = aliases[clean] || [];
  const fuzzyKey = Object.keys(aliases).find((key) => normalize(key) === normalize(clean) || normalize(clean).includes(normalize(key)));
  return [clean, ...direct, ...(fuzzyKey ? aliases[fuzzyKey] : [])];
}

function detectConstant(values) {
  const clean = values.map((value) => String(value).trim()).filter(Boolean);
  if (!clean.length) return null;
  const first = clean[0];
  return clean.every((value) => value === first) ? first : null;
}

function derivedRuleName(header) {
  const clean = normalize(header);
  if (clean === "序号" || clean === "编号") return "自动序号";
  if (clean === "型号") return "清洗型号";
  if (clean.includes("快查型号")) return "清洗型号";
  if (clean.includes("产品名称") || clean === "商品名称") return "组合产品名称";
  if (clean === "品牌") return "模板/文件推断品牌";
  return "";
}

function aggregateRows(sourceRows, template) {
  const rows = sourceRows.map((row) => standardizeSourceRow(row, template)).filter((row) => hasValue(row.model) || hasValue(row.productType));
  const groups = new Map();

  for (const row of rows) {
    const key = makeGroupKey(row);
    if (!groups.has(key)) groups.set(key, createGroup(row));
    mergeIntoGroup(groups.get(key), row);
  }

  return [...groups.values()].map((group, index) => finalizeGroup(group, index));
}

function standardizeSourceRow(row, template) {
  const modelRaw = findAny(row, ["型号", "款号", "货号", "产品型号", "快查型号"]);
  const productName = findAny(row, ["产品名称", "商品名称", "品名", "名称"]);
  const series = findAny(row, ["系列"]);
  const spec = findAny(row, ["规格", "容量", "功率"]);
  const brand = inferBrand(row, template);
  const category2 = inferCategory2(row, template);
  const category3 = inferCategory3(row, template);
  const reservePrice = toCleanNumber(findExact(row, ["备货商谈价", "商谈价", "出货价", "供货价", "代发价"]));
  const previousPrice = firstValue(toCleanNumber(findExact(row, ["前期进货价"])), reservePrice);
  const purchasePrice = firstValue(toCleanNumber(findExact(row, ["进货价", "成本价"])), estimatePurchasePrice(reservePrice));
  const retailPrice = toCleanNumber(findExact(row, ["零售价", "京东价", "市场价", "销售价"]));
  const activityPrice = toCleanNumber(findExact(row, ["日常价", "活动价", "新活动价", "促销价"]));
  const dropShipCost = toCleanNumber(findExact(row, ["代发价"]));
  const model = cleanModel(modelRaw);

  return {
    __aggregatedSource: true,
    sourceMeta: row.__sourceMeta || {},
    brand,
    category2,
    category3,
    productType: normalizeProductType(productName || series || category3),
    series,
    productName,
    spec,
    capacity: extractCapacity([spec, productName, series, modelRaw].join(" ")),
    power: extractPower([spec, productName, series, modelRaw].join(" ")),
    model,
    modelRaw,
    color: extractColor(modelRaw),
    image: findAny(row, ["图片", "图", "image", "photo"]),
    boxSpec: findAny(row, ["箱规"]),
    grossWeight: findAny(row, ["毛重", "重量"]),
    barcode: findAny(row, ["条码", "69码", "编码"]),
    reservePrice,
    previousPrice,
    purchasePrice,
    retailPrice,
    activityPrice,
    bidPrice: findScenarioPrice(row, ["投标价"], purchasePrice, 1.06),
    projectPrice: findScenarioPrice(row, ["集采价", "项目价", "集采价/项目"], purchasePrice, 1.12),
    dropshipPrice: findScenarioPrice(row, ["一件代发", "代发价"], purchasePrice, 1.17),
    dropShipCost,
    link: findAny(row, ["链接", "京东链接", "商品链接", "网址"]),
    sales: findAny(row, ["销量"]),
    freight: findAny(row, ["代发运费", "运费"]),
    updateTime: findAny(row, ["报价更新时间", "更新时间", "日期"]),
    cooperationLevel: findAny(row, ["合作等级", "等级"]),
    status: findAny(row, ["供货状态", "状态"]),
    note: findAny(row, ["备注", "推荐理由", "卖点"])
  };
}

function makeGroupKey(row) {
  const priceBand = [row.reservePrice, row.retailPrice, row.activityPrice].map((value) => hasValue(value) ? value : "").join("/");
  return [
    normalize(row.brand),
    normalize(row.category2),
    normalize(row.category3),
    normalize(row.productType),
    normalize(row.capacity || row.spec),
    priceBand
  ].join("|");
}

function createGroup(row) {
  return {
    brand: row.brand,
    category2: row.category2,
    category3: row.category3,
    productType: row.productType,
    series: row.series,
    spec: row.spec,
    capacity: row.capacity,
    power: row.power,
    boxSpec: row.boxSpec,
    grossWeight: row.grossWeight,
    reservePrice: row.reservePrice,
    previousPrice: row.previousPrice,
    purchasePrice: row.purchasePrice,
    retailPrice: row.retailPrice,
    activityPrice: row.activityPrice,
    bidPrice: row.bidPrice,
    projectPrice: row.projectPrice,
    dropshipPrice: row.dropshipPrice,
    dropShipCost: row.dropShipCost,
    freight: row.freight,
    updateTime: row.updateTime,
    cooperationLevel: row.cooperationLevel,
    sales: row.sales,
    models: new Set(),
    rawModels: new Set(),
    colors: new Set(),
    images: new Set(),
    links: new Set(),
    barcodes: new Set(),
    statuses: new Set(),
    notes: new Set(),
    sourceNames: new Set(),
    count: 0
  };
}

function mergeIntoGroup(group, row) {
  group.count += 1;
  addIfValue(group.models, row.model);
  addIfValue(group.rawModels, row.modelRaw);
  addIfValue(group.colors, row.color);
  addIfValue(group.images, row.image);
  addIfValue(group.links, row.link);
  addIfValue(group.barcodes, row.barcode);
  addIfValue(group.statuses, row.status);
  addIfValue(group.notes, row.note);
  addIfValue(group.sourceNames, row.sourceMeta?.sheetName || row.sourceMeta?.fileName);

  group.brand ||= row.brand;
  group.category2 ||= row.category2;
  group.category3 ||= row.category3;
  group.productType ||= row.productType;
  group.series ||= row.series;
  group.spec ||= row.spec;
  group.capacity ||= row.capacity;
  group.power ||= row.power;
  group.boxSpec ||= row.boxSpec;
  group.grossWeight ||= row.grossWeight;
  group.reservePrice = firstValue(group.reservePrice, row.reservePrice);
  group.previousPrice = firstValue(group.previousPrice, row.previousPrice);
  group.purchasePrice = firstValue(group.purchasePrice, row.purchasePrice);
  group.retailPrice = firstValue(group.retailPrice, row.retailPrice);
  group.activityPrice = firstValue(group.activityPrice, row.activityPrice);
  group.bidPrice = firstValue(group.bidPrice, row.bidPrice);
  group.projectPrice = firstValue(group.projectPrice, row.projectPrice);
  group.dropshipPrice = firstValue(group.dropshipPrice, row.dropshipPrice);
  group.dropShipCost = firstValue(group.dropShipCost, row.dropShipCost);
  group.freight = firstValue(group.freight, row.freight);
  group.updateTime = firstValue(group.updateTime, row.updateTime);
  group.cooperationLevel = firstValue(group.cooperationLevel, row.cooperationLevel);
  group.sales = firstValue(group.sales, row.sales);
}

function finalizeGroup(group, index) {
  const models = [...group.models].filter(Boolean);
  const colors = [...group.colors].filter(Boolean);
  const notes = [...group.notes].filter(Boolean);
  const links = [...group.links].filter(Boolean);
  const quickModels = collapseModelRoots(models);

  return {
    __aggregated: true,
    sequence: index + 1,
    brand: group.brand,
    category2: group.category2,
    category3: group.category3,
    productType: group.productType,
    series: group.series,
    spec: group.spec,
    capacity: group.capacity,
    power: group.power,
    boxSpec: group.boxSpec,
    grossWeight: group.grossWeight,
    reservePrice: group.reservePrice,
    previousPrice: group.previousPrice,
    purchasePrice: group.purchasePrice,
    retailPrice: group.retailPrice,
    activityPrice: group.activityPrice,
    bidPrice: group.bidPrice,
    projectPrice: group.projectPrice,
    dropshipPrice: group.dropshipPrice,
    dropShipCost: group.dropShipCost,
    freight: group.freight,
    updateTime: group.updateTime,
    cooperationLevel: group.cooperationLevel,
    sales: group.sales,
    models,
    quickModels,
    colors,
    imageText: makeImageText(group.images),
    linkText: links.join("\n"),
    barcodeText: [...group.barcodes].filter(Boolean).join("\n"),
    statusText: [...group.statuses].filter(Boolean).join(" / "),
    noteText: buildGroupNote(group, models, colors, notes),
    sourceText: [...group.sourceNames].filter(Boolean).join(" / "),
    skuCount: group.count
  };
}

function resolveAggregatedValue(item, group, rowIndex, template, sheetRowIndex) {
  const targetHeader = item.targetHeader;
  const clean = normalize(targetHeader);
  const constant = detectConstant(template.rows.slice(0, 5).map((row) => row[targetHeader]).filter(hasValue));
  const excelRow = sheetRowIndex + 1;
  const index = item.targetIndex;

  if (clean === "序号" || clean === "编号") return rowIndex + 1;
  if (clean.includes("图片")) return group.imageText || "图片待补充";
  if (clean === "型号" || clean.includes("供应商型号")) return group.models.join("\n");
  if (clean.includes("快查型号") || clean.includes("快盘型号")) return group.quickModels.join("\n") || group.models.join("\n");
  if (clean.includes("产品名称") || clean.includes("商品名称") || clean === "品名") return buildTargetProductName(group);
  if (clean === "品牌") return group.brand;
  if (clean.includes("二级品类")) return group.category2 || "";
  if (clean.includes("三级品类")) return group.category3 || group.productType || "";
  if (clean.includes("毛重")) return group.grossWeight;
  if (clean.includes("箱规")) return group.boxSpec;
  if (clean.includes("报价更新时间")) return group.updateTime;
  if (clean.includes("合作等级")) return group.cooperationLevel;
  if (clean.includes("代发运费")) return group.freight;
  if (clean.includes("销量")) return group.sales;
  if (clean.includes("规格") || clean.includes("容量") || clean.includes("功率")) return [group.capacity || group.spec, group.power].filter(Boolean).join(" ");
  if (clean.includes("备货") || clean.includes("商谈价")) return group.reservePrice;
  if (clean.includes("前期进货价")) return group.previousPrice;
  if (clean.includes("进货价") || clean.includes("出货价")) return group.purchasePrice;
  if (clean.includes("零售价") || clean.includes("京东价") || clean.includes("市场价") || clean.includes("销售价")) return group.retailPrice;
  if (clean.includes("活动价") || clean.includes("日常价") || clean.includes("促销价")) return group.activityPrice;
  if (clean.includes("折扣率") && index <= 30) return percentFormula(`M${excelRow}`, `L${excelRow}`);
  if (clean.includes("毛利率") && index >= 30) return marginFormula(scenarioPriceCell(index, excelRow), excelRow);
  if (clean.includes("销售折扣")) return percentFormula(scenarioPriceCell(index, excelRow), `L${excelRow}`);
  if (clean === "check") return checkFormula(scenarioPriceCell(index, excelRow), excelRow);
  if (clean.includes("投标价")) return group.bidPrice;
  if (clean.includes("集采价") || clean.includes("项目价")) return group.projectPrice;
  if (clean.includes("一件代发")) return group.dropshipPrice;
  if (clean.includes("代发价")) return group.dropShipCost || group.dropshipPrice;
  if (clean.includes("链接") || clean.includes("url")) return group.linkText;
  if (clean.includes("条码") || clean.includes("69码") || clean.includes("编码")) return group.barcodeText;
  if (clean.includes("状态")) return group.statusText;
  if (clean.includes("颜色")) return group.colors.join("\n");
  if (clean.includes("备注") || clean.includes("推荐") || clean.includes("理由") || clean.includes("卖点") || clean.includes("说明")) return group.noteText;
  if (clean.includes("数量") || clean.includes("sku")) return group.skuCount;
  if (constant !== null && shouldKeepTemplateConstant(targetHeader)) return constant;
  return "";
}

function buildWorkbook(template, sourceRows, plan) {
  const workbook = cloneWorkbook(template.workbook);
  const sheet = workbook.Sheets[template.sheetName];
  const headerRow = template.headerRowIndex;
  const startRow = headerRow + 1;
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const templateDataRow = findTemplateDataRow(template);
  const outputHeaders = getOutputHeaders(template);
  const maxColumn = Math.max(outputHeaders.length - 1, range.e.c);
  const outputRows = sourceRows.length ? sourceRows : [{}];

  writeOutputHeaders(sheet, headerRow, outputHeaders);
  clearDataArea(sheet, startRow, range.e.r, maxColumn);

  outputRows.forEach((sourceRow, rowIndex) => {
    plan.forEach((item) => {
      const address = XLSX.utils.encode_cell({ r: startRow + rowIndex, c: item.targetIndex });
      const value = resolveValue(item, sourceRow, rowIndex, template, startRow + rowIndex);
      const templateAddress = XLSX.utils.encode_cell({ r: templateDataRow, c: item.targetIndex });
      const styleSource = sheet[templateAddress];
      sheet[address] = makeCell(value, styleSource);
    });
  });

  applyOutputLayout(sheet, startRow, outputRows.length, maxColumn, templateDataRow);
  workbook.Workbook = workbook.Workbook || {};
  workbook.Workbook.CalcPr = { calcMode: "auto", fullCalcOnLoad: true };

  sheet["!ref"] = XLSX.utils.encode_range({
    s: range.s,
    e: {
      r: Math.max(startRow + outputRows.length - 1, headerRow),
      c: maxColumn
    }
  });

  return workbook;
}

function cloneWorkbook(workbook) {
  return XLSX.read(XLSX.write(workbook, { bookType: "xlsx", type: "array", cellStyles: true }), {
    type: "array",
    cellDates: true,
    cellNF: true,
    cellStyles: true
  });
}

function findTemplateDataRow(template) {
  for (let r = template.headerRowIndex + 1; r < template.matrix.length; r += 1) {
    if ((template.matrix[r] || []).some(hasValue)) return r;
  }
  return template.headerRowIndex + 1;
}

function clearDataArea(sheet, startRow, endRow, maxColumn) {
  for (let r = startRow; r <= endRow; r += 1) {
    for (let c = 0; c <= maxColumn; c += 1) {
      const address = XLSX.utils.encode_cell({ r, c });
      if (sheet[address]) {
        const styleShell = copyCellFormat(sheet[address]);
        if (Object.keys(styleShell).length) sheet[address] = styleShell;
        else delete sheet[address];
      }
    }
  }
}

function resolveValue(item, sourceRow, rowIndex, template, sheetRowIndex = rowIndex + 1) {
  if (sourceRow.__aggregated) {
    return resolveAggregatedValue(item, sourceRow, rowIndex, template, sheetRowIndex);
  }

  if (item.type === "source") {
    const direct = getSourceValue(sourceRow, item.sourceHeader);
    if (hasValue(direct)) return direct;

    const derived = derivedRuleName(item.targetHeader);
    if (derived) return deriveValue(derived, item.targetHeader, sourceRow, rowIndex, template);

    return findAny(sourceRow, aliasTerms(item.targetHeader));
  }
  if (item.type === "constant") return item.value;
  if (item.type === "derived") return deriveValue(item.rule, item.targetHeader, sourceRow, rowIndex, template);
  return "";
}

function deriveValue(rule, targetHeader, sourceRow, rowIndex, template) {
  if (rule === "自动序号") return rowIndex + 1;
  if (rule === "清洗型号") return cleanModel(findAny(sourceRow, ["型号", "款号", "货号", "产品型号"]));
  if (rule === "组合产品名称") return composeProductName(sourceRow, template);
  if (rule === "模板/文件推断品牌") return inferBrand(sourceRow, template);
  return "";
}

function getSourceValue(sourceRow, header) {
  if (sourceRow[header] !== undefined) return sourceRow[header];
  const key = Object.keys(sourceRow).find((item) => normalize(item) === normalize(header));
  return key ? sourceRow[key] : "";
}

function findExact(sourceRow, headers) {
  const wanted = headers.map(normalize);
  const key = Object.keys(sourceRow).find((item) => wanted.includes(normalize(item)));
  return key ? sourceRow[key] : "";
}

function findAny(sourceRow, headers) {
  for (const header of headers) {
    const direct = Object.keys(sourceRow).find((key) => aliasTerms(header).map(normalize).includes(normalize(key)));
    if (direct && hasValue(sourceRow[direct])) return sourceRow[direct];
  }
  return "";
}

function estimatePurchasePrice(reservePrice) {
  if (typeof reservePrice !== "number") return reservePrice || "";
  return roundPrice(reservePrice * 1.1);
}

function findScenarioPrice(row, headers, cost, multiplier) {
  const direct = toCleanNumber(findExact(row, headers));
  if (hasValue(direct)) return direct;
  if (typeof cost === "number") return roundPrice(cost * multiplier);
  return "";
}

function roundPrice(value) {
  return Math.round((Number(value) + Number.EPSILON) * 100) / 100;
}

function cleanModel(value) {
  const text = String(value ?? "").trim();
  const match = text.match(/[A-Z0-9]+(?:[-_/][A-Z0-9]+)+(?:\/[A-Z0-9]+)?/i);
  return match ? match[0].replace(/[，,。；;：:\s]+$/g, "") : text;
}

function composeProductName(sourceRow, template) {
  const existing = findAny(sourceRow, ["产品名称", "商品名称", "品名", "名称"]);
  if (hasValue(existing) && normalizeHeaderName(existing).length > 2) return existing;

  const brand = inferBrand(sourceRow, template);
  const series = findAny(sourceRow, ["系列", "品类", "产品名称"]);
  const spec = findAny(sourceRow, ["规格"]);
  const note = findAny(sourceRow, ["备注"]);
  const model = findAny(sourceRow, ["型号", "款号"]);
  return [brand, series, spec, note, model].filter(hasValue).join(" ");
}

function inferCategory2(sourceRow, template) {
  const direct = findAny(sourceRow, ["二级品类", "大类", "类目"]);
  if (hasValue(direct)) return direct;
  const text = `${sourceRow.__sourceMeta?.fileName || ""} ${sourceRow.__sourceMeta?.sheetName || ""}`;
  if (/移动电源|数码|充电宝|3c/i.test(text)) return "3C数码";
  if (/个护|小电|电吹风|电饭煲|电动牙刷|净水器/i.test(text)) return "家用电器";
  return "";
}

function inferCategory3(sourceRow, template) {
  const direct = findAny(sourceRow, ["三级品类", "小类", "产品名称", "系列"]);
  const text = `${sourceRow.__sourceMeta?.fileName || ""} ${sourceRow.__sourceMeta?.sheetName || ""} ${direct}`;
  if (/移动电源|充电宝/i.test(text)) return "移动电源";
  if (/电吹风/i.test(text)) return "电吹风";
  if (/电饭煲/i.test(text)) return "电饭煲";
  if (/蒸汽|熨/i.test(text)) return "熨烫机";
  if (/牙刷/i.test(text)) return "电动牙刷";
  if (/净水/i.test(text)) return "净水器";
  if (hasValue(direct)) return direct;
  return "";
}

function inferBrand(sourceRow, template) {
  const direct = findAny(sourceRow, ["品牌"]);
  if (hasValue(direct)) return direct;
  const text = `${sourceRow.__sourceMeta?.fileName || ""} ${sourceRow.__sourceMeta?.sheetName || ""}`;
  if (/飞利浦|philips/i.test(text)) return "飞利浦";
  if (/松下|panasonic/i.test(text)) return "松下";
  return "";
}

function normalizeProductType(value) {
  const text = String(value ?? "").trim();
  if (/移动电源|充电宝/i.test(text)) return "移动电源";
  if (/电吹风/i.test(text)) return "电吹风";
  if (/电饭煲/i.test(text)) return "电饭煲";
  if (/牙刷/i.test(text)) return "电动牙刷";
  if (/净水/i.test(text)) return "净水器";
  if (/熨|蒸汽/i.test(text)) return "熨烫机";
  return text;
}

function extractCapacity(text) {
  const value = String(text ?? "");
  const match = value.match(/\d+(?:\.\d+)?\s*(?:mAh|mah|毫安|毫安时|L|升|ml|ML)/i);
  return match ? match[0].replace(/\s+/g, "") : "";
}

function extractPower(text) {
  const value = String(text ?? "");
  const match = value.match(/(?:^|[^\w])(\d+(?:\.\d+)?\s*W)(?=$|[^\w])/i);
  return match ? match[1].replace(/\s+/g, "") : "";
}

function extractColor(value) {
  const text = String(value ?? "").trim();
  const match = text.match(/(黑|白|蓝|红|粉|绿|紫|灰|银|金|橙|黄|棕|雅黑|亮白|玫瑰金)$/);
  return match ? match[1] : "";
}

function toCleanNumber(value) {
  if (typeof value === "number") return value;
  const text = String(value ?? "").trim();
  if (!text) return "";
  const match = text.replace(/,/g, "").match(/-?\d+(?:\.\d+)?/);
  return match ? Number(match[0]) : text;
}

function addIfValue(set, value) {
  if (!hasValue(value)) return;
  String(value).split(/\r?\n/).map((item) => item.trim()).filter(Boolean).forEach((item) => set.add(item));
}

function firstValue(current, next) {
  return hasValue(current) ? current : next;
}

function collapseModelRoots(models) {
  const roots = new Set();
  for (const model of models) {
    const root = String(model).replace(/(黑|白|蓝|红|粉|绿|紫|灰|银|金|橙|黄|棕|雅黑|亮白|玫瑰金)$/g, "");
    addIfValue(roots, root);
  }
  return [...roots];
}

function makeImageText(images) {
  const list = [...images].filter(Boolean);
  if (list.length) return list.join("\n");
  return "图片待补充";
}

function buildTargetProductName(group) {
  const bits = [group.brand, group.productType || group.category3, group.capacity || group.spec, group.power, group.series]
    .filter(Boolean);
  return [...new Set(bits)].join(" ");
}

function buildGroupNote(group, models, colors, notes) {
  const parts = [];
  if (notes.length) parts.push(notes.join("；"));
  if (colors.length) parts.push(`颜色/款式：${colors.join("、")}`);
  if (models.length > 1) parts.push(`合并 ${models.length} 个型号`);
  if (group.boxSpec) parts.push(`箱规：${group.boxSpec}`);
  if (group.sourceNames.size) parts.push(`来源：${[...group.sourceNames].join(" / ")}`);
  return parts.join("\n");
}

function shouldKeepTemplateConstant(header) {
  const clean = normalize(header);
  return clean.includes("品类") || clean.includes("品牌") || clean.includes("单位") || clean.includes("平台");
}

function scenarioPriceCell(index, excelRow) {
  if (index >= 38) return `AN${excelRow}`;
  if (index >= 34) return `AJ${excelRow}`;
  return `AF${excelRow}`;
}

function costFormula(excelRow) {
  return `IF(K${excelRow}<>"",K${excelRow},IF(J${excelRow}<>"",J${excelRow},I${excelRow}))`;
}

function percentFormula(numerator, denominator) {
  return {
    formula: `IFERROR(${numerator}/${denominator},"")`,
    numberFormat: "0%"
  };
}

function marginFormula(priceCell, excelRow) {
  return {
    formula: `IFERROR((${priceCell}-${costFormula(excelRow)})/${priceCell},"")`,
    numberFormat: "0%"
  };
}

function checkFormula(priceCell, excelRow) {
  return {
    formula: `IF(OR(${priceCell}="",${costFormula(excelRow)}="",${priceCell}=0),"缺数据",IF((${priceCell}-${costFormula(excelRow)})/${priceCell}>=0,"OK","亏损"))`,
    numberFormat: "@",
    valueType: "s"
  };
}

function writeOutputHeaders(sheet, headerRow, outputHeaders) {
  outputHeaders.forEach((header, c) => {
    const address = XLSX.utils.encode_cell({ r: headerRow, c });
    const templateCell = sheet[address] || {};
    sheet[address] = makeCell(header, templateCell);
    sheet[address].s = headerStyle(c);
  });
}

function headerStyle(index) {
  const isYellow = [10, 15, 16, 35, 39].includes(index);
  const isOrange = index === 31;
  const isGreen = [33, 37, 41].includes(index);
  const isDark = [27, 28, 29].includes(index);
  return {
    fill: {
      patternType: "solid",
      fgColor: { rgb: isOrange ? "FFC000" : isGreen ? "92D050" : isYellow ? "FFFF00" : isDark ? "000000" : "D9EAD3" }
    },
    font: { bold: true, color: { rgb: isDark ? "FFFFFF" : "000000" } },
    alignment: { horizontal: "center", vertical: "center", wrapText: true },
    border: borderStyle()
  };
}

function bodyStyle(columnIndex, baseStyle = {}) {
  const fillColumns = [27, 30, 31, 34, 35, 38, 39];
  return {
    ...baseStyle,
    fill: fillColumns.includes(columnIndex) ? { patternType: "solid", fgColor: { rgb: "FFF2CC" } } : baseStyle.fill,
    alignment: { ...(baseStyle.alignment || {}), horizontal: "center", vertical: "center", wrapText: true },
    border: borderStyle()
  };
}

function borderStyle() {
  const line = { style: "thin", color: { rgb: "808080" } };
  return { top: line, bottom: line, left: line, right: line };
}

function applyOutputLayout(sheet, startRow, rowCount, maxColumn, templateDataRow) {
  if (!sheet["!rows"]) sheet["!rows"] = [];
  const baseHeight = sheet["!rows"][templateDataRow] || {};
  sheet["!rows"][0] = { ...(sheet["!rows"][0] || {}), hpt: 68 };
  for (let offset = 0; offset < rowCount; offset += 1) {
    sheet["!rows"][startRow + offset] = { ...baseHeight, hpt: Math.max(baseHeight.hpt || 72, 72) };
  }

  sheet["!cols"] = buildColumnWidths(sheet["!cols"], maxColumn);

  for (let r = startRow; r < startRow + rowCount; r += 1) {
    for (let c = 0; c <= maxColumn; c += 1) {
      const address = XLSX.utils.encode_cell({ r, c });
      if (!sheet[address]) sheet[address] = makeCell("", {});
      sheet[address].s = bodyStyle(c, sheet[address].s || {});
    }
  }
}

function buildColumnWidths(existingCols = [], maxColumn) {
  const widths = [9.2, 20.9, 17.1, 19.8, 35.9, 14.8, 13, 13, 11.8, 13, 13, 13, 13, 23.1, 9, 13, 13, 9, 13, 17, 9, 9, 21.9, 9, 9, 9, 24.2, 9, 13, 13, 11.6, 11.6, 11.6, 13, 13, 11.6, 11.6, 13, 13, 11.6, 11.6, 13];
  return Array.from({ length: maxColumn + 1 }, (_, index) => ({
    ...(existingCols[index] || {}),
    wch: widths[index] || 12
  }));
}

function makeCell(value, styleSource) {
  const cell = copyCellFormat(styleSource || {});
  if (value && typeof value === "object" && !(value instanceof Date) && Object.prototype.hasOwnProperty.call(value, "formula")) {
    cell.t = value.valueType || "n";
    cell.f = value.formula.replace(/^=/, "");
    if (Object.prototype.hasOwnProperty.call(value, "value")) cell.v = value.value;
    if (value.numberFormat) cell.z = value.numberFormat;
  } else if (value instanceof Date) {
    cell.t = "d";
    cell.v = value;
  } else if (typeof value === "number") {
    cell.t = "n";
    cell.v = value;
  } else if (typeof value === "boolean") {
    cell.t = "b";
    cell.v = value;
  } else if (value === null || value === undefined || value === "") {
    cell.t = "s";
    cell.v = "";
  } else {
    cell.t = "s";
    cell.v = String(value);
  }
  return cell;
}

function copyCellFormat(cell) {
  const copy = {};
  ["s", "z"].forEach((key) => {
    if (cell && cell[key] !== undefined) copy[key] = cell[key];
  });
  return copy;
}

function renderMapping(plan, rowCount, rawRowCount = rowCount, summaries = []) {
  mappingBody.innerHTML = "";
  const visible = plan.filter((item) => item.type !== "empty" || item.score > 0).slice(0, 60);
  for (const item of visible) {
    const tr = document.createElement("tr");
    const confidenceClass = item.score < 0.62 ? "confidence low" : "confidence";
    tr.innerHTML = `
      <td>${escapeHtml(item.targetHeader)}</td>
      <td>${escapeHtml(mappingLabel(item))}</td>
      <td class="${confidenceClass}">${Math.round(item.score * 100)}%</td>
    `;
    mappingBody.appendChild(tr);
  }

  if (!visible.length) {
    mappingBody.innerHTML = `<tr><td colspan="3" class="empty">暂无映射结果</td></tr>`;
  }
  summaryText.textContent = summaries.length
    ? `${summaries.join("；")}。模板字段按原列顺序输出。`
    : `已将 ${rawRowCount} 条 SKU 聚合为 ${rowCount} 行目标格式数据，模板字段按原列顺序输出。`;
}

function mappingLabel(item) {
  if (item.type === "source") return `来源字段：${item.sourceHeader}`;
  if (item.type === "derived") return `派生规则：${item.rule}`;
  if (item.type === "constant") return `模板固定值：${item.value}`;
  return "留空";
}

function markDone() {
  document.querySelectorAll(".step").forEach((step) => step.classList.add("done"));
}

function downloadConvertedFile() {
  if (!convertedResults.length) return;
  convertedResults.forEach((result, index) => {
    window.setTimeout(() => {
      XLSX.writeFile(result.workbook, result.fileName, {
        bookType: "xlsx",
        cellStyles: true
      });
    }, index * 400);
  });
}

function makeOutputName(name) {
  const baseName = String(name || "原始表格").replace(/\.xlsx$/i, "");
  return `转换结果_${baseName}.xlsx`;
}

function normalizeHeaderName(value) {
  return String(value ?? "").replace(/\s+/g, "").trim();
}

function normalize(value) {
  return normalizeHeaderName(value)
    .toLowerCase()
    .replace(/[()（）【】\[\]{}<>《》:：;；,，.。/\\|_\-—~、"'“”‘’]/g, "");
}

function hasValue(value) {
  return value !== null && value !== undefined && String(value).trim() !== "";
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
