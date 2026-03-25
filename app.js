// 물류비 계산 챗봇 - 상태 관리 및 로직

const RATES = {
  domestic: {
    name: '국내 택배',
    base: { light: 3000, medium: 5000, heavy: 8000, extraHeavy: 12000 },
    perKg: { light: 0, medium: 0, heavy: 0, extraHeavy: 0 },
    weightRanges: [
      { key: 'light', label: '~5kg', max: 5 },
      { key: 'medium', label: '5~10kg', max: 10 },
      { key: 'heavy', label: '10~20kg', max: 20 },
      { key: 'extraHeavy', label: '20~30kg', max: 30 },
    ],
  },
  international_air: {
    name: '국제 항공',
    perKg: 15000,
    base: 25000,
  },
  international_sea: {
    name: '국제 해운',
    perCbm: 150000,
    base: 50000,
  },
  ftl: {
    name: '차량 운송 (FTL)',
    rates: {
      '1t': 150000,
      '2.5t': 250000,
      '5t': 400000,
      '11t': 700000,
      '25t': 1200000,
    },
  },
  warehouse: {
    name: '창고 보관',
    perPalletPerDay: 1500,
    handlingPerPallet: 3000,
  },
};

let state = {
  step: 'init',
  type: null,
  data: {},
};

const chatMessages = document.getElementById('chatMessages');
const quickButtons = document.getElementById('quickButtons');
const userInput = document.getElementById('userInput');

// 초기화
window.addEventListener('DOMContentLoaded', () => {
  botMessage('안녕하세요! 물류비 계산 챗봇입니다.\n어떤 물류 비용을 계산하고 싶으신가요?');
  showQuickButtons([
    { label: '국내 택배', value: 'domestic' },
    { label: '국제 항공', value: 'international_air' },
    { label: '국제 해운', value: 'international_sea' },
    { label: '차량 운송', value: 'ftl' },
    { label: '창고 보관', value: 'warehouse' },
  ]);
  state.step = 'select_type';
});

userInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') sendMessage();
});

function sendMessage() {
  const text = userInput.value.trim();
  if (!text) return;
  userMessage(text);
  userInput.value = '';
  processInput(text);
}

function userMessage(text) {
  appendMessage(text, 'user');
}

function botMessage(text) {
  appendMessage(text, 'bot');
}

function resultMessage(text) {
  appendMessage(text, 'result');
}

function appendMessage(text, type) {
  const div = document.createElement('div');
  div.className = `message ${type}`;
  div.textContent = text;
  chatMessages.appendChild(div);
  chatMessages.scrollTop = chatMessages.scrollHeight;
}

function showQuickButtons(buttons) {
  quickButtons.innerHTML = '';
  buttons.forEach((btn) => {
    const el = document.createElement('button');
    el.className = 'quick-btn';
    el.textContent = btn.label;
    el.onclick = () => {
      userMessage(btn.label);
      quickButtons.innerHTML = '';
      processInput(btn.value);
    };
    quickButtons.appendChild(el);
  });
}

function clearQuickButtons() {
  quickButtons.innerHTML = '';
}

function formatCurrency(num) {
  return num.toLocaleString('ko-KR') + '원';
}

function parseNumber(text) {
  const cleaned = text.replace(/[,\s원kg개일팔레트cbmCBM]/gi, '');
  const num = parseFloat(cleaned);
  return isNaN(num) ? null : num;
}

// 입력 처리 - 상태 머신
function processInput(input) {
  clearQuickButtons();

  switch (state.step) {
    case 'select_type':
      handleSelectType(input);
      break;
    case 'domestic_weight':
      handleDomesticWeight(input);
      break;
    case 'domestic_quantity':
      handleDomesticQuantity(input);
      break;
    case 'air_weight':
      handleAirWeight(input);
      break;
    case 'air_quantity':
      handleAirQuantity(input);
      break;
    case 'sea_cbm':
      handleSeaCbm(input);
      break;
    case 'ftl_vehicle':
      handleFtlVehicle(input);
      break;
    case 'ftl_distance':
      handleFtlDistance(input);
      break;
    case 'warehouse_pallets':
      handleWarehousePallets(input);
      break;
    case 'warehouse_days':
      handleWarehouseDays(input);
      break;
    case 'done':
      handleDone(input);
      break;
    default:
      resetChat();
  }
}

function handleSelectType(input) {
  const typeMap = {
    domestic: 'domestic',
    국내: 'domestic',
    '국내 택배': 'domestic',
    택배: 'domestic',
    international_air: 'international_air',
    국제항공: 'international_air',
    '국제 항공': 'international_air',
    항공: 'international_air',
    international_sea: 'international_sea',
    국제해운: 'international_sea',
    '국제 해운': 'international_sea',
    해운: 'international_sea',
    ftl: 'ftl',
    차량: 'ftl',
    '차량 운송': 'ftl',
    트럭: 'ftl',
    warehouse: 'warehouse',
    창고: 'warehouse',
    '창고 보관': 'warehouse',
    보관: 'warehouse',
  };

  const type = typeMap[input.toLowerCase()] || typeMap[input];
  if (!type) {
    botMessage('죄송합니다. 아래 옵션 중 하나를 선택해 주세요.');
    showQuickButtons([
      { label: '국내 택배', value: 'domestic' },
      { label: '국제 항공', value: 'international_air' },
      { label: '국제 해운', value: 'international_sea' },
      { label: '차량 운송', value: 'ftl' },
      { label: '창고 보관', value: 'warehouse' },
    ]);
    return;
  }

  state.type = type;
  state.data = {};

  switch (type) {
    case 'domestic':
      botMessage('국내 택배 비용을 계산합니다.\n화물의 무게(kg)를 입력해 주세요.');
      showQuickButtons([
        { label: '3kg', value: '3' },
        { label: '7kg', value: '7' },
        { label: '15kg', value: '15' },
        { label: '25kg', value: '25' },
      ]);
      state.step = 'domestic_weight';
      break;
    case 'international_air':
      botMessage('국제 항공 운송 비용을 계산합니다.\n화물의 총 무게(kg)를 입력해 주세요.');
      showQuickButtons([
        { label: '10kg', value: '10' },
        { label: '50kg', value: '50' },
        { label: '100kg', value: '100' },
        { label: '500kg', value: '500' },
      ]);
      state.step = 'air_weight';
      break;
    case 'international_sea':
      botMessage('국제 해운 운송 비용을 계산합니다.\n화물의 부피(CBM, 입방미터)를 입력해 주세요.\n\n💡 CBM = 가로(m) × 세로(m) × 높이(m)');
      showQuickButtons([
        { label: '1 CBM', value: '1' },
        { label: '5 CBM', value: '5' },
        { label: '10 CBM', value: '10' },
        { label: '20 CBM', value: '20' },
      ]);
      state.step = 'sea_cbm';
      break;
    case 'ftl':
      botMessage('차량 운송(FTL) 비용을 계산합니다.\n차량 톤수를 선택해 주세요.');
      showQuickButtons([
        { label: '1톤', value: '1t' },
        { label: '2.5톤', value: '2.5t' },
        { label: '5톤', value: '5t' },
        { label: '11톤', value: '11t' },
        { label: '25톤', value: '25t' },
      ]);
      state.step = 'ftl_vehicle';
      break;
    case 'warehouse':
      botMessage('창고 보관 비용을 계산합니다.\n보관할 팔레트 수를 입력해 주세요.');
      showQuickButtons([
        { label: '10개', value: '10' },
        { label: '50개', value: '50' },
        { label: '100개', value: '100' },
        { label: '500개', value: '500' },
      ]);
      state.step = 'warehouse_pallets';
      break;
  }
}

// 국내 택배
function handleDomesticWeight(input) {
  const weight = parseNumber(input);
  if (!weight || weight <= 0 || weight > 30) {
    botMessage('1~30 사이의 무게(kg)를 입력해 주세요.');
    return;
  }
  state.data.weight = weight;
  botMessage('수량(박스 수)을 입력해 주세요.');
  showQuickButtons([
    { label: '1개', value: '1' },
    { label: '5개', value: '5' },
    { label: '10개', value: '10' },
    { label: '50개', value: '50' },
  ]);
  state.step = 'domestic_quantity';
}

function handleDomesticQuantity(input) {
  const qty = parseNumber(input);
  if (!qty || qty <= 0) {
    botMessage('1 이상의 수량을 입력해 주세요.');
    return;
  }
  state.data.quantity = qty;
  calculateDomestic();
}

function calculateDomestic() {
  const { weight, quantity } = state.data;
  const ranges = RATES.domestic.weightRanges;
  let tier = ranges[ranges.length - 1];
  for (const r of ranges) {
    if (weight <= r.max) {
      tier = r;
      break;
    }
  }
  const unitPrice = RATES.domestic.base[tier.key];
  const totalPrice = unitPrice * quantity;
  const discount = quantity >= 50 ? 0.1 : quantity >= 20 ? 0.05 : 0;
  const discountAmount = Math.round(totalPrice * discount);
  const finalPrice = totalPrice - discountAmount;

  let result = `📦 국내 택배 비용 견적\n`;
  result += `─────────────────\n`;
  result += `무게: ${weight}kg (${tier.label} 구간)\n`;
  result += `수량: ${quantity}박스\n`;
  result += `단가: ${formatCurrency(unitPrice)}/박스\n`;
  result += `소계: ${formatCurrency(totalPrice)}\n`;
  if (discount > 0) {
    result += `할인: -${formatCurrency(discountAmount)} (${discount * 100}%)\n`;
  }
  result += `─────────────────\n`;
  result += `총 비용: ${formatCurrency(finalPrice)}`;
  if (discount > 0) {
    result += `\n\n💡 ${quantity}박스 이상 대량 할인이 적용되었습니다.`;
  }

  resultMessage(result);
  showRestartButtons();
}

// 국제 항공
function handleAirWeight(input) {
  const weight = parseNumber(input);
  if (!weight || weight <= 0) {
    botMessage('0보다 큰 무게(kg)를 입력해 주세요.');
    return;
  }
  state.data.weight = weight;
  botMessage('수량(건수)을 입력해 주세요.');
  showQuickButtons([
    { label: '1건', value: '1' },
    { label: '3건', value: '3' },
    { label: '5건', value: '5' },
  ]);
  state.step = 'air_quantity';
}

function handleAirQuantity(input) {
  const qty = parseNumber(input);
  if (!qty || qty <= 0) {
    botMessage('1 이상의 수량을 입력해 주세요.');
    return;
  }
  state.data.quantity = qty;
  calculateAir();
}

function calculateAir() {
  const { weight, quantity } = state.data;
  const rate = RATES.international_air;
  const freightPerUnit = rate.base + weight * rate.perKg;
  const fuelSurcharge = Math.round(freightPerUnit * 0.15);
  const securityFee = 5000;
  const unitTotal = freightPerUnit + fuelSurcharge + securityFee;
  const totalPrice = unitTotal * quantity;

  let result = `✈️ 국제 항공 운송 비용 견적\n`;
  result += `─────────────────\n`;
  result += `무게: ${weight}kg × ${quantity}건\n`;
  result += `기본 운임: ${formatCurrency(rate.base)}\n`;
  result += `중량 운임: ${weight}kg × ${formatCurrency(rate.perKg)} = ${formatCurrency(weight * rate.perKg)}\n`;
  result += `유류할증료: ${formatCurrency(fuelSurcharge)} (15%)\n`;
  result += `보안료: ${formatCurrency(securityFee)}\n`;
  result += `건당 비용: ${formatCurrency(unitTotal)}\n`;
  result += `─────────────────\n`;
  result += `총 비용: ${formatCurrency(totalPrice)}`;
  result += `\n\n💡 실제 비용은 부피무게와 실무게 중 큰 값이 적용됩니다.`;

  resultMessage(result);
  showRestartButtons();
}

// 국제 해운
function handleSeaCbm(input) {
  const cbm = parseNumber(input);
  if (!cbm || cbm <= 0) {
    botMessage('0보다 큰 CBM 값을 입력해 주세요.');
    return;
  }
  state.data.cbm = cbm;
  calculateSea();
}

function calculateSea() {
  const { cbm } = state.data;
  const rate = RATES.international_sea;
  const freight = cbm * rate.perCbm;
  const thc = 50000; // 터미널 처리비
  const docFee = 30000; // 서류비
  const customsClearance = 80000; // 통관비
  const totalPrice = rate.base + freight + thc + docFee + customsClearance;

  let result = `🚢 국제 해운 운송 비용 견적\n`;
  result += `─────────────────\n`;
  result += `부피: ${cbm} CBM\n`;
  result += `기본 운임: ${formatCurrency(rate.base)}\n`;
  result += `해상 운임: ${cbm} CBM × ${formatCurrency(rate.perCbm)} = ${formatCurrency(freight)}\n`;
  result += `터미널 처리비(THC): ${formatCurrency(thc)}\n`;
  result += `서류비(D/O): ${formatCurrency(docFee)}\n`;
  result += `통관비: ${formatCurrency(customsClearance)}\n`;
  result += `─────────────────\n`;
  result += `총 비용: ${formatCurrency(totalPrice)}`;
  result += `\n\n💡 FCL/LCL 여부, 목적지에 따라 실제 비용은 달라질 수 있습니다.`;

  resultMessage(result);
  showRestartButtons();
}

// 차량 운송
function handleFtlVehicle(input) {
  const vehicleMap = {
    '1t': '1t',
    '1톤': '1t',
    '2.5t': '2.5t',
    '2.5톤': '2.5t',
    '5t': '5t',
    '5톤': '5t',
    '11t': '11t',
    '11톤': '11t',
    '25t': '25t',
    '25톤': '25t',
  };
  const vehicle = vehicleMap[input.toLowerCase()] || vehicleMap[input];
  if (!vehicle) {
    botMessage('차량 톤수를 선택해 주세요.');
    showQuickButtons([
      { label: '1톤', value: '1t' },
      { label: '2.5톤', value: '2.5t' },
      { label: '5톤', value: '5t' },
      { label: '11톤', value: '11t' },
      { label: '25톤', value: '25t' },
    ]);
    return;
  }
  state.data.vehicle = vehicle;
  botMessage('운송 거리(km)를 입력해 주세요.');
  showQuickButtons([
    { label: '50km', value: '50' },
    { label: '100km', value: '100' },
    { label: '200km', value: '200' },
    { label: '400km', value: '400' },
  ]);
  state.step = 'ftl_distance';
}

function handleFtlDistance(input) {
  const distance = parseNumber(input);
  if (!distance || distance <= 0) {
    botMessage('0보다 큰 거리(km)를 입력해 주세요.');
    return;
  }
  state.data.distance = distance;
  calculateFtl();
}

function calculateFtl() {
  const { vehicle, distance } = state.data;
  const baseRate = RATES.ftl.rates[vehicle];
  const distanceFactor = distance <= 100 ? 1.0 : distance <= 200 ? 1.3 : distance <= 300 ? 1.6 : 2.0;
  const freightCost = Math.round(baseRate * distanceFactor);
  const tollEstimate = Math.round(distance * 120);
  const totalPrice = freightCost + tollEstimate;

  let result = `🚛 차량 운송(FTL) 비용 견적\n`;
  result += `─────────────────\n`;
  result += `차량: ${vehicle} 트럭\n`;
  result += `거리: ${distance}km\n`;
  result += `기본 운임: ${formatCurrency(baseRate)}\n`;
  result += `거리 가산: ×${distanceFactor} = ${formatCurrency(freightCost)}\n`;
  result += `통행료(추정): ${formatCurrency(tollEstimate)}\n`;
  result += `─────────────────\n`;
  result += `총 비용: ${formatCurrency(totalPrice)}`;
  result += `\n\n💡 실제 비용은 경로, 시간대, 부가서비스에 따라 달라질 수 있습니다.`;

  resultMessage(result);
  showRestartButtons();
}

// 창고 보관
function handleWarehousePallets(input) {
  const pallets = parseNumber(input);
  if (!pallets || pallets <= 0) {
    botMessage('1 이상의 팔레트 수를 입력해 주세요.');
    return;
  }
  state.data.pallets = pallets;
  botMessage('보관 기간(일)을 입력해 주세요.');
  showQuickButtons([
    { label: '7일', value: '7' },
    { label: '14일', value: '14' },
    { label: '30일', value: '30' },
    { label: '90일', value: '90' },
  ]);
  state.step = 'warehouse_days';
}

function handleWarehouseDays(input) {
  const days = parseNumber(input);
  if (!days || days <= 0) {
    botMessage('1 이상의 기간(일)을 입력해 주세요.');
    return;
  }
  state.data.days = days;
  calculateWarehouse();
}

function calculateWarehouse() {
  const { pallets, days } = state.data;
  const rate = RATES.warehouse;
  const storageCost = pallets * days * rate.perPalletPerDay;
  const handlingIn = pallets * rate.handlingPerPallet;
  const handlingOut = pallets * rate.handlingPerPallet;
  const discount = days >= 90 ? 0.15 : days >= 30 ? 0.1 : 0;
  const subtotal = storageCost + handlingIn + handlingOut;
  const discountAmount = Math.round(storageCost * discount);
  const totalPrice = subtotal - discountAmount;

  let result = `🏭 창고 보관 비용 견적\n`;
  result += `─────────────────\n`;
  result += `팔레트: ${pallets}개\n`;
  result += `기간: ${days}일\n`;
  result += `보관료: ${pallets} × ${days}일 × ${formatCurrency(rate.perPalletPerDay)} = ${formatCurrency(storageCost)}\n`;
  result += `입고 하역비: ${pallets} × ${formatCurrency(rate.handlingPerPallet)} = ${formatCurrency(handlingIn)}\n`;
  result += `출고 하역비: ${pallets} × ${formatCurrency(rate.handlingPerPallet)} = ${formatCurrency(handlingOut)}\n`;
  if (discount > 0) {
    result += `장기 보관 할인: -${formatCurrency(discountAmount)} (보관료 ${discount * 100}%)\n`;
  }
  result += `─────────────────\n`;
  result += `총 비용: ${formatCurrency(totalPrice)}`;
  if (discount > 0) {
    result += `\n\n💡 ${days}일 이상 장기 보관 할인이 적용되었습니다.`;
  }

  resultMessage(result);
  showRestartButtons();
}

// 재시작
function showRestartButtons() {
  state.step = 'done';
  setTimeout(() => {
    botMessage('다른 물류비도 계산해 보시겠어요?');
    showQuickButtons([
      { label: '다시 계산하기', value: 'restart' },
      { label: '국내 택배', value: 'domestic' },
      { label: '국제 항공', value: 'international_air' },
      { label: '국제 해운', value: 'international_sea' },
      { label: '차량 운송', value: 'ftl' },
      { label: '창고 보관', value: 'warehouse' },
    ]);
  }, 500);
}

function handleDone(input) {
  if (input === 'restart') {
    resetChat();
  } else {
    state.step = 'select_type';
    handleSelectType(input);
  }
}

function resetChat() {
  state = { step: 'init', type: null, data: {} };
  botMessage('어떤 물류 비용을 계산하고 싶으신가요?');
  showQuickButtons([
    { label: '국내 택배', value: 'domestic' },
    { label: '국제 항공', value: 'international_air' },
    { label: '국제 해운', value: 'international_sea' },
    { label: '차량 운송', value: 'ftl' },
    { label: '창고 보관', value: 'warehouse' },
  ]);
  state.step = 'select_type';
}
