(function () {
  "use strict";

  const app = document.getElementById("app");
  if (!app) return;

  /** 웹에서 입력하는 변수 (나중 계산에 사용) */
  const inputs = {
    areaM2: "",
    householdCount: "",
    avgDedicatedAreaM2: "85",
    checkGeothermal: false,
    checkDistrictHeating: false,
    checkPv: false,
    checkBipv: false,
    geothermalCapacityKw: "",
    solarPvKwp: "",
    solarBapvKwp: "",
    solarBipvKwp: "",
    pipeCheck100A: false,
    pipeCheck150A: false,
    pipeCheck200A: false,
    pipeCheck250A: false,
    pipeCheck300A: false,
    pipeCheck350A: false,
    pipeCheck400A: false,
    pipeLength100A: "",
    pipeLength150A: "",
    pipeLength200A: "",
    pipeLength250A: "",
    pipeLength300A: "",
    pipeLength350A: "",
    pipeLength400A: ""
  };

  inputs.primaryEnergySafetyFactor = "1";
  inputs.smpWonPerKwh = "100";
  inputs.gasWonPerMj = "22";
  inputs.geothermalOptimize = false;
  inputs.optimizerTargetSelfSufficiency = "20";
  inputs.optimizerMode = "investment";

  var COST_PER_M2 = 2500000;

  /** 첫 화면은 간이 분석(기존 '최적값찾기' 탭 4번 패널) */
  var currentTab = 4;
  var TAB_TITLES = {
    1: "투자비산출",
    2: "경제성분석",
    3: "민감도분석",
    4: "간이 분석",
    5: "최종보고서",
    6: "단위 환산",
    7: "저장·불러오기"
  };

  var SAVE_SLOT_KEY = "seoulEnergy_slot_";

  /** 개발자용 디폴트 데이터 (코드에 정의된 프리셋). 있으면 해당 슬롯 버튼 초록색 표시 */
  var DEV_SLOTS = {
    1: {
      areaM2: "220722",
      householdCount: "2235",
      avgDedicatedAreaM2: "72",
      checkGeothermal: true,
      checkDistrictHeating: false,
      checkPv: true,
      checkBapv: false,
      checkBipv: false,
      geothermalCapacityKw: "3140",
      solarPvKwp: "1712",
      solarBapvKwp: "",
      solarBipvKwp: "",
      pipeCheck100A: false,
      pipeCheck150A: false,
      pipeCheck200A: false,
      pipeCheck250A: false,
      pipeCheck300A: false,
      pipeCheck350A: false,
      pipeCheck400A: false,
      pipeLength100A: "",
      pipeLength150A: "",
      pipeLength200A: "",
      pipeLength250A: "",
      pipeLength300A: "",
      pipeLength350A: "",
      pipeLength400A: "",
      smpWonPerKwh: "100",
      gasWonPerMj: "22",
      geothermalOptimize: true,
      primaryEnergySafetyFactor: "1"
    },
    2: null,
    3: null,
    4: null,
    5: null,
    6: null,
    7: null,
    8: null,
    9: null,
    10: null
  };

  /** 저장/불러오기 후 전체 갱신 */
  function refreshAll() {
    updateAreaPyeong();
    updateConstructionCost();
    updateGeothermalHouseholds();
    updatePrimaryEnergyRequired();
    updatePrimaryEnergyProduction();
    updateSelfSufficiencyRate();
    updateAcquisitionTaxSave();
    updateAllCosts();
    updateGasWonPerKwh();
    updateGasAndElectricityUsage();
    updateEnergyCosts();
    updateNpvIrrReport();
    updateSensitivityTable();
    updateFinalReport();
  }

  /** 현재 DOM 입력값을 기준으로 inputs를 강제 동기화 */
  function syncInputsFromDom() {
    var latest = getInputsForSave();
    var key;
    for (key in latest) {
      if (!latest.hasOwnProperty(key)) continue;
      inputs[key] = latest[key];
    }
  }

  /** 현재 폼 값으로 저장용 객체 생성 */
  function getInputsForSave() {
    var data = {};
    var key;
    for (key in inputs) {
      if (!inputs.hasOwnProperty(key)) continue;
      var el = document.getElementById(key);
      if (el) {
        if (el.type === "checkbox") data[key] = el.checked;
        else data[key] = el.value;
      } else {
        data[key] = inputs[key];
      }
    }
    return data;
  }

  /** 불러온 데이터를 inputs와 DOM에 반영 후 갱신 */
  function applyLoadedData(data) {
    var key;
    for (key in data) {
      if (!data.hasOwnProperty(key)) continue;
      inputs[key] = data[key];
      var el = document.getElementById(key);
      if (el) {
        if (el.type === "checkbox") el.checked = !!data[key];
        else el.value = data[key];
      }
    }
    [["checkGeothermal", "renewableRowGeothermal"], ["checkPv", "renewableRowPv"], ["checkBapv", "renewableRowBapv"], ["checkBipv", "renewableRowBipv"]].forEach(function (arr) {
      var row = document.getElementById(arr[1]);
      if (row) row.style.display = inputs[arr[0]] ? "block" : "none";
    });
    ["100A", "150A", "200A", "250A", "300A", "350A", "400A"].forEach(function (suffix) {
      var row = document.getElementById("pipeRow" + suffix);
      if (row) row.style.display = inputs["pipeCheck" + suffix] ? "block" : "none";
    });
    var mode = inputs.optimizerMode;
    if (mode === "investment" || mode === "economics") {
      app.querySelectorAll(".optimizer-toggle-btn").forEach(function (b) {
        b.classList.toggle("is-active", b.getAttribute("data-optimizer-mode") === mode);
      });
    }
    refreshAll();
    onSlotDataLoaded();
  }

  function updateSlotButtons() {
    for (var n = 1; n <= 10; n++) {
      var btn = document.querySelector(".slot-btn[data-slot=\"" + n + "\"]");
      if (!btn) continue;
      var raw = typeof localStorage !== "undefined" ? localStorage.getItem(SAVE_SLOT_KEY + n) : null;
      if (raw) btn.classList.add("is-saved"); else btn.classList.remove("is-saved");
    }
  }

  function updateDevSlotButtons() {
    for (var n = 1; n <= 10; n++) {
      var btn = document.querySelector(".dev-slot-btn[data-dev-slot=\"" + n + "\"]");
      if (!btn) continue;
      if (DEV_SLOTS[n]) btn.classList.add("is-saved"); else btn.classList.remove("is-saved");
    }
  }

  /** 슬롯 버튼·저장 버튼 바인딩 (render 내부에서 호출) */
  function bindSlotAndSaveButtons() {
    app.querySelectorAll(".dev-slot-btn").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var n = parseInt(btn.getAttribute("data-dev-slot"), 10);
        if (!Number.isFinite(n) || n < 1 || n > 10) return;
        var data = DEV_SLOTS[n];
        if (!data || typeof data !== "object") return;
        applyLoadedData(data);
      });
    });
    app.querySelectorAll(".slot-btn").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var n = parseInt(btn.getAttribute("data-slot"), 10);
        if (!Number.isFinite(n) || n < 1 || n > 10) return;
        var raw = typeof localStorage !== "undefined" ? localStorage.getItem(SAVE_SLOT_KEY + n) : null;
        if (!raw) return;
        try {
          var data = JSON.parse(raw);
          if (data && typeof data === "object") applyLoadedData(data);
        } catch (e) {}
      });
    });
    [["saveBtnTab1", "saveSlotTab1"]].forEach(function (pair) {
      var saveBtn = document.getElementById(pair[0]);
      var slotSelect = document.getElementById(pair[1]);
      if (saveBtn && slotSelect) {
        saveBtn.addEventListener("click", function () {
          var n = parseInt(slotSelect.value, 10);
          if (!Number.isFinite(n) || n < 1 || n > 10) return;
          var data = getInputsForSave();
          try {
            if (typeof localStorage !== "undefined") {
              localStorage.setItem(SAVE_SLOT_KEY + n, JSON.stringify(data));
              updateSlotButtons();
            }
          } catch (e) {}
        });
      }
    });
    var deleteBtn = document.getElementById("saveDeleteBtn1");
    var slotSelectForDelete = document.getElementById("saveSlotTab1");
    if (deleteBtn && slotSelectForDelete) {
      deleteBtn.addEventListener("click", function () {
        var n = parseInt(slotSelectForDelete.value, 10);
        if (!Number.isFinite(n) || n < 1 || n > 10) return;
        try {
          if (typeof localStorage !== "undefined") {
            localStorage.removeItem(SAVE_SLOT_KEY + n);
            updateSlotButtons();
          }
        } catch (e) {}
      });
    }
    updateSlotButtons();
    updateDevSlotButtons();
  }

  /** ? 버튼용 도움말 메모 (data-help id → 메모 텍스트, 단가는 getHelpText에서 처리) */
  var HELP_MEMOS = {
    areaM2: "공사비 기준: '25년 건축정보시스템 평균 주거용 건축 공사비",
    householdCount: "지열 3USRT = 85㎡ 1세대 공급",
    avgDedicatedAreaM2: "국민평형 = 85㎡",
    primaryEnergySafetyFactor: "지역난방 비공급 구역 1차에너지 소요량 산정 시 곱하는 안전율. 기본 1, projection 시 변경 가능.",
    pipeCheck: "열수송관 구경별 m당 단가는 각 행의 ? 를 누르면 확인할 수 있습니다.",
    reportPrimaryEnergyRequired: "지열 공급 구역은 120 kWh/㎡·yr, 비공급 구역(지역난방)은 120×0.375 + 120×0.625×(0.728/1.1)×안전율(kWh/㎡·yr)로 단위소요량을 적용합니다. 연면적을 지열/비공급 비율로 나누어 합산한 값이 1차에너지 소요량(자립률 분모)입니다.",
    reportPrimaryEnergyProduction: "지열·PV·BAPV·BIPV 설비가 연간 생산하는 1차에너지 합계입니다. 자립률 계산의 분자로 사용됩니다.",
    reportSelfSufficiencyRate: "1차에너지생산량 ÷ 1차에너지소요량 × 100 입니다. 이 값으로 ZEB 등급(1~5등급)을 판정합니다.",
    reportAcquisitionTaxSave: "공사비의 3.16%에 ZEB 등급별 비율(1~3등급 20%, 4등급 18%, 5등급 15%)을 곱한 취득세 절감액입니다.",
    reportTotalEnergyFacilityCost: "지열·PV·BAPV·BIPV·열수송관 비용을 모두 합산한 추가 에너지설비 투자비입니다.",
    reportCostAfterAcquisitionTaxSave: "추가 에너지설비 투자비에서 취득세 절감액을 뺀, 취득세 경감을 반영한 실질 투자비입니다.",
    reportAdditionalEnergyFacilityCostTab2: "경제성 분석·간이 투자회수기간에 사용하는 추가 에너지설비 투자비입니다. 지열 설치로 보일러·에어컨을 설치하지 않아도 되는 효과를 반영하여, 지열 투자비의 3/4만 반영합니다(대체 설비 비용을 1/4로 가정). '지열 최적화' 체크 시 지열 비용을 절반으로 보는 옵션도 함께 적용됩니다.",
    reportAcquisitionTaxSaveTab2: "공사비의 3.16%에 ZEB 등급별 비율(1~3등급 20%, 4등급 18%, 5등급 15%)을 곱한 취득세 절감액입니다.",
    economicsElectricityUse: "연면적·전력 비중(37.5%)·120 kWh/㎡·yr 등으로 산출한 연간 전력 사용량입니다.",
    economicsElectricityPrice: "전기 단가(원/kWh). SMP 등 적용 단가를 입력합니다.",
    economicsGasUse: "연면적·가스 비중(62.5%)·120 kWh/㎡·yr 등으로 산출한 연간 가스 사용량입니다.",
    economicsGasPrice: "가스 단가(원/MJ).",
    economicsElectricitySave: "지열 냉방 대체(COP 기준) 절감과 PV·BAPV·BIPV 발전분(1차에너지÷2.75×단가)을 지열세대 비율로 반영한 전력요금 절감액입니다.",
    economicsGasSave: "지열 난방·급탕 대체(COP 4)로 인한 가스요금 절감에서 지열 대체 전력 비용을 뺀 금액을 지열세대 비율로 반영한 값입니다.",
    economicsTotalSave: "전력요금 절감과 가스요금 절감의 합계입니다.",
    economicsPaybackPeriod: "(추가 에너지설비 투자비 − 취득세 절감) ÷ 총 에너지비용 절감으로 구한 간이 투자회수기간(연)입니다.",
    economicsAreaChangeCost: "면적 증감에 따른 비용입니다."
  };

  function render() {
    app.innerHTML = `
      <div class="card">
        <header class="app-bar">
          <div class="app-bar-title">
            <span class="app-brand">SE Platform</span>
            <h1 class="app-page-title" id="appPageTitle">${TAB_TITLES[currentTab] || ""}</h1>
          </div>
          <button type="button" class="app-menu-btn" id="appMenuBtn" aria-expanded="false" aria-controls="appMenu">메뉴</button>
        </header>
        <nav id="appMenu" class="app-menu" hidden aria-label="전체 메뉴">
          <p class="app-menu-group">빠른 분석</p>
          <button type="button" class="tab-btn ${currentTab === 4 ? "is-active" : ""}" data-tab="4">간이 분석<span class="tab-btn-desc">부지 조건 → 추천 조합</span></button>
          <p class="app-menu-group">상세 분석</p>
          <button type="button" class="tab-btn ${currentTab === 1 ? "is-active" : ""}" data-tab="1">투자비산출<span class="tab-btn-desc">설비 용량·열수송관 직접 입력</span></button>
          <button type="button" class="tab-btn ${currentTab === 2 ? "is-active" : ""}" data-tab="2">경제성분석<span class="tab-btn-desc">에너지 단가·NPV·IRR</span></button>
          <button type="button" class="tab-btn ${currentTab === 3 ? "is-active" : ""}" data-tab="3">민감도분석<span class="tab-btn-desc">변수별 시나리오 비교</span></button>
          <button type="button" class="tab-btn ${currentTab === 5 ? "is-active" : ""}" data-tab="5">최종보고서<span class="tab-btn-desc">출력·엑셀 내보내기</span></button>
          <p class="app-menu-group">도구</p>
          <button type="button" class="tab-btn ${currentTab === 6 ? "is-active" : ""}" data-tab="6">단위 환산<span class="tab-btn-desc">kW↔USRT, 면적↔태양광 용량, 개략 단가</span></button>
          <button type="button" class="tab-btn ${currentTab === 7 ? "is-active" : ""}" data-tab="7">저장·불러오기<span class="tab-btn-desc">슬롯 10개, 개발자 프리셋</span></button>
        </nav>
        <div class="app-back-row" id="appBackRow" ${currentTab === 4 ? "hidden" : ""}>
          <button type="button" class="tab-btn app-back-btn" data-tab="4">‹ 간이 분석으로</button>
        </div>
        <div id="tabPanel1" class="tab-panel ${currentTab === 1 ? "is-active" : ""}">

        <div class="form-two-cols form-input-cols">
          <div class="form-col form-col-left">
            <div class="form-section form-section-grid">
              <div class="form-row">
                <div class="form-row-head">
                  <label>연면적 <span class="unit">(m²)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="areaM2">?</button>
                </div>
                <input type="number" id="areaM2" placeholder="예: 10000" min="0" step="0.01" value="${inputs.areaM2}" />
                <span class="result-frame result-frame-construction" id="constructionCost">공사비: —</span>
                <span class="result-frame result-frame-pyeong"><span id="areaPyeong">— 평</span></span>
              </div>
              <div class="form-row">
                <div class="form-row-head">
                  <label>세대수 <span class="unit">(세대)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="householdCount">?</button>
                </div>
                <input type="number" id="householdCount" placeholder="예: 100" min="0" step="1" value="${inputs.householdCount}" />
                <span class="result-frame result-frame-household">
                  <span id="geothermalHouseholds">지열세대: —</span><br/>
                  <span id="districtHeatingHouseholds">지역난방세대: —</span><br/>
                  <span id="nonGeothermalHouseholds">개별난방세대: —</span>
                </span>
              </div>
              <div class="form-row">
                <div class="form-row-head">
                  <label>평균 전용면적 <span class="unit">(m²)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="avgDedicatedAreaM2">?</button>
                </div>
                <input type="number" id="avgDedicatedAreaM2" placeholder="예: 85" min="0" step="0.01" value="${inputs.avgDedicatedAreaM2}" />
              </div>
              <div class="form-row">
                <div class="form-row-head">
                  <label>1차에너지 안전율 <span class="unit">(지역난방 비공급 구역)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="primaryEnergySafetyFactor">?</button>
                </div>
                <input type="number" id="primaryEnergySafetyFactor" placeholder="1" min="0.01" step="0.01" value="${inputs.primaryEnergySafetyFactor}" />
              </div>
            </div>
          </div>
          <div class="form-col form-col-middle">
            <div class="form-section form-section-grid">
              <div class="form-row">
                <div class="form-row-head">
                  <span class="form-row-head-label">지역난방 여부</span>
                </div>
                <div class="pipe-check-wrap">
                  <label class="pipe-check"><input type="checkbox" id="checkDistrictHeating" ${inputs.checkDistrictHeating ? "checked" : ""}> 지역난방</label>
                </div>
              </div>
              <div class="form-row renewable-check-row">
                <div class="form-row-head">
                  <span class="form-row-head-label">신재생 설비</span>
                </div>
                <div class="pipe-check-wrap">
                  <label class="pipe-check"><input type="checkbox" id="checkGeothermal" ${inputs.checkGeothermal ? "checked" : ""}> 지열</label>
                  <label class="pipe-check"><input type="checkbox" id="checkPv" ${inputs.checkPv ? "checked" : ""}> PV</label>
                  <label class="pipe-check"><input type="checkbox" id="checkBapv" ${inputs.checkBapv ? "checked" : ""}> BAPV</label>
                  <label class="pipe-check"><input type="checkbox" id="checkBipv" ${inputs.checkBipv ? "checked" : ""}> BIPV</label>
                </div>
              </div>
              <div id="renewableRowGeothermal" class="form-row renewable-input-row" style="display:${inputs.checkGeothermal ? "block" : "none"}">
                <div class="form-row-head">
                  <label>지열 설치용량 <span class="unit">(kW)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="geothermalCapacityKw">?</button>
                </div>
                <input type="number" id="geothermalCapacityKw" placeholder="예: 50" min="0" step="0.01" value="${inputs.geothermalCapacityKw}" />
                <span id="costGeothermal" class="cost-display">—</span>
              </div>
              <div id="renewableRowPv" class="form-row renewable-input-row" style="display:${inputs.checkPv ? "block" : "none"}">
                <div class="form-row-head">
                  <label>PV 설치용량 <span class="unit">(kWp)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="solarPvKwp">?</button>
                </div>
                <input type="number" id="solarPvKwp" placeholder="예: 0" min="0" step="0.01" value="${inputs.solarPvKwp}" />
                <span id="costPv" class="cost-display">—</span>
              </div>
              <div id="renewableRowBapv" class="form-row renewable-input-row" style="display:${inputs.checkBapv ? "block" : "none"}">
                <div class="form-row-head">
                  <label>BAPV 설치용량 <span class="unit">(kWp)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="solarBapvKwp">?</button>
                </div>
                <input type="number" id="solarBapvKwp" placeholder="예: 0" min="0" step="0.01" value="${inputs.solarBapvKwp}" />
                <span id="costBapv" class="cost-display">—</span>
              </div>
              <div id="renewableRowBipv" class="form-row renewable-input-row" style="display:${inputs.checkBipv ? "block" : "none"}">
                <div class="form-row-head">
                  <label>BIPV 설치용량 <span class="unit">(kWp)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="solarBipvKwp">?</button>
                </div>
                <input type="number" id="solarBipvKwp" placeholder="예: 0" min="0" step="0.01" value="${inputs.solarBipvKwp}" />
                <span id="costBipv" class="cost-display">—</span>
              </div>
              <div class="form-row pipe-check-row">
                <div class="form-row-head">
                  <span class="form-row-head-label">열수송관 구경</span>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeCheck">?</button>
                </div>
                <div class="pipe-check-wrap">
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck100A" ${inputs.pipeCheck100A ? "checked" : ""}> 100A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck150A" ${inputs.pipeCheck150A ? "checked" : ""}> 150A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck200A" ${inputs.pipeCheck200A ? "checked" : ""}> 200A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck250A" ${inputs.pipeCheck250A ? "checked" : ""}> 250A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck300A" ${inputs.pipeCheck300A ? "checked" : ""}> 300A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck350A" ${inputs.pipeCheck350A ? "checked" : ""}> 350A</label>
                  <label class="pipe-check"><input type="checkbox" id="pipeCheck400A" ${inputs.pipeCheck400A ? "checked" : ""}> 400A</label>
                </div>
              </div>
              <div id="pipeRow100A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck100A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 100A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength100A">?</button>
                </div>
                <input type="number" id="pipeLength100A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength100A}" />
                <span id="costPipe100A" class="cost-display">—</span>
              </div>
              <div id="pipeRow150A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck150A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 150A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength150A">?</button>
                </div>
                <input type="number" id="pipeLength150A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength150A}" />
                <span id="costPipe150A" class="cost-display">—</span>
              </div>
              <div id="pipeRow200A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck200A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 200A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength200A">?</button>
                </div>
                <input type="number" id="pipeLength200A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength200A}" />
                <span id="costPipe200A" class="cost-display">—</span>
              </div>
              <div id="pipeRow250A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck250A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 250A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength250A">?</button>
                </div>
                <input type="number" id="pipeLength250A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength250A}" />
                <span id="costPipe250A" class="cost-display">—</span>
              </div>
              <div id="pipeRow300A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck300A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 300A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength300A">?</button>
                </div>
                <input type="number" id="pipeLength300A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength300A}" />
                <span id="costPipe300A" class="cost-display">—</span>
              </div>
              <div id="pipeRow350A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck350A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 350A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength350A">?</button>
                </div>
                <input type="number" id="pipeLength350A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength350A}" />
                <span id="costPipe350A" class="cost-display">—</span>
              </div>
              <div id="pipeRow400A" class="form-row pipe-input-row" style="display:${inputs.pipeCheck400A ? "block" : "none"}">
                <div class="form-row-head">
                  <label>열수송관 길이 400A <span class="unit">(m)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="pipeLength400A">?</button>
                </div>
                <input type="number" id="pipeLength400A" placeholder="예: 0" min="0" step="0.01" value="${inputs.pipeLength400A}" />
                <span id="costPipe400A" class="cost-display">—</span>
              </div>
            </div>
          </div>
        </div>

        <div class="report-tab">
          <h2 class="report-tab-title">보고서</h2>
          <div class="report-frame form-three-cols">
            <div class="report-col report-col-1">
              <div class="report-row">
                <div class="report-row-head">
                  <label>1차에너지 소요량 <span class="unit">(자립률 분모)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportPrimaryEnergyRequired">?</button>
                </div>
                <span id="primaryEnergyRequired" class="report-value">—</span>
              </div>
            </div>
            <div class="report-col report-col-2">
              <div class="report-row">
                <div class="report-row-head">
                  <label>1차에너지생산량 <span class="unit">(자립률 분자)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportPrimaryEnergyProduction">?</button>
                </div>
                <span id="primaryEnergyProduction" class="report-value">—</span>
              </div>
              <div class="report-row">
                <div class="report-row-head">
                  <label>자립률 <span class="unit">(생산량/소요량×100)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportSelfSufficiencyRate">?</button>
                </div>
                <span id="selfSufficiencyRate" class="report-value">—</span>
                <span id="reportGradeLabel" class="report-grade">—</span>
              </div>
              <div class="report-row">
                <div class="report-row-head">
                  <label>취득세 절감 <span class="unit">(ZEB 등급 적용)</span></label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportAcquisitionTaxSave">?</button>
                </div>
                <span id="acquisitionTaxSave" class="report-value">—</span>
              </div>
            </div>
            <div class="report-col report-col-3">
              <div class="report-row">
                <div class="report-row-head">
                  <label>추가 에너지설비 투자비</label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportTotalEnergyFacilityCost">?</button>
                </div>
                <span id="totalEnergyFacilityCost" class="report-value report-value-total">—</span>
              </div>
              <div class="report-row">
                <div class="report-row-head">
                  <label>취득세 경감 적용 투자비</label>
                  <button type="button" class="help-btn" aria-label="도움말" data-help="reportCostAfterAcquisitionTaxSave">?</button>
                </div>
                <span id="costAfterAcquisitionTaxSave" class="report-value report-value-total">—</span>
              </div>
            </div>
          </div>
        </div>
        </div>

        <div id="tabPanel2" class="tab-panel ${currentTab === 2 ? "is-active" : ""}">
          <div class="economics-cols form-two-cols form-input-cols">
            <div class="form-col form-col-left economics-col-left">
              <div class="economics-section">
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>추가 에너지설비 투자비</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="reportAdditionalEnergyFacilityCostTab2">?</button>
                  </div>
                  <div class="economics-row-value-wrap">
                    <span id="totalEnergyFacilityCostTab2" class="economics-value">—</span>
                    <label class="economics-check"><input type="checkbox" id="geothermalOptimize" ${inputs.geothermalOptimize ? "checked" : ""}> 지열 최적화</label>
                  </div>
                </div>
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>취득세 절감</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="reportAcquisitionTaxSaveTab2">?</button>
                  </div>
                  <span id="acquisitionTaxSaveTab2" class="economics-value">—</span>
                </div>
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>면적 증감 비용</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsAreaChangeCost">?</button>
                  </div>
                  <span id="areaChangeCostTab2" class="economics-value">—</span>
                </div>
              </div>
            </div>
            <div class="form-col form-col-middle economics-col-right">
              <div class="economics-section">
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>전기사용량 <span class="unit">(자동 산출)</span></label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsElectricityUse">?</button>
                  </div>
                  <span id="totalElectricityUseKwh" class="economics-value">—</span>
                </div>
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>전기요금 <span class="unit">(원/kWh)</span></label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsElectricityPrice">?</button>
                  </div>
                  <input type="number" id="smpWonPerKwh" placeholder="100" min="0" step="0.01" value="${inputs.smpWonPerKwh}" />
                </div>
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>가스사용량 <span class="unit">(자동 산출)</span></label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsGasUse">?</button>
                  </div>
                  <span id="totalGasUseKwh" class="economics-value">—</span>
                  <span id="totalGasUseMj" class="economics-value-sub">—</span>
                </div>
                <div class="economics-row">
                  <div class="economics-row-head">
                    <label>가스요금 <span class="unit">(원/MJ)</span></label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsGasPrice">?</button>
                  </div>
                  <input type="number" id="gasWonPerMj" placeholder="22" min="0" step="0.01" value="${inputs.gasWonPerMj}" />
                  <span id="gasWonPerKwh" class="economics-calc">— 원/kWh</span>
                </div>
              </div>
            </div>
          </div>
          <div class="economics-report-tab">
            <h2 class="report-tab-title">최종 레포트</h2>
            <div class="report-frame economics-report-frame">
              <div class="report-col report-col-1">
                <div class="report-row">
                  <div class="report-row-head">
                    <label>전력요금 절감</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsElectricitySave">?</button>
                  </div>
                  <span id="electricityCostSave" class="report-value">—</span>
                </div>
              </div>
              <div class="report-col report-col-2">
                <div class="report-row">
                  <div class="report-row-head">
                    <label>가스요금 절감</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsGasSave">?</button>
                  </div>
                  <span id="gasCostSave" class="report-value">—</span>
                </div>
              </div>
              <div class="report-col report-col-3">
                <div class="report-row">
                  <div class="report-row-head">
                    <label>총 에너지비용 절감</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsTotalSave">?</button>
                  </div>
                  <span id="totalEnergyCostSave" class="report-value report-value-total">—</span>
                </div>
                <div class="report-row">
                  <div class="report-row-head">
                    <label>간이 투자회수기간</label>
                    <button type="button" class="help-btn" aria-label="도움말" data-help="economicsPaybackPeriod">?</button>
                  </div>
                  <span id="paybackPeriod" class="report-value">—</span>
                </div>
              </div>
            </div>
            <div class="npv-irr-section">
              <p class="npv-irr-assumptions" id="npvIrrAssumptions">자기자본 100% · 할인율 4.5% · 물가상승 2% · 20년 · 세율 25%</p>
              <div class="npv-irr-result">
                <div class="npv-irr-item">
                  <span class="npv-irr-label">NPV</span>
                  <span id="npvValue" class="npv-irr-value">—</span>
                </div>
                <div class="npv-irr-item">
                  <span class="npv-irr-label">IRR</span>
                  <span id="irrValue" class="npv-irr-value">—</span>
                </div>
              </div>
              <div class="projection-table-wrap">
                <table class="projection-table" aria-label="20년 세전·세후이익 프로젝션">
                  <thead>
                    <tr>
                      <th>연도</th>
                      <th>세전이익</th>
                      <th>세금</th>
                      <th>세후이익</th>
                      <th>NPV</th>
                    </tr>
                  </thead>
                  <tbody id="projectionTableBody">
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>

        <div id="tabPanel3" class="tab-panel ${currentTab === 3 ? "is-active" : ""}">
          <div class="sensitivity-section">
            <div class="sensitivity-controls">
              <div class="sensitivity-control-row">
                <label for="sensitivityRange">민감도 범위 <span class="unit">(%)</span></label>
                <input type="number" id="sensitivityRange" value="10" min="1" max="50" step="1" />
              </div>
              <div class="sensitivity-control-row">
                <label for="sensitivityVariable">변수 선택</label>
                <select id="sensitivityVariable" aria-label="민감도 변수">
                  <option value="investment">투자비</option>
                  <option value="smp">전기세</option>
                  <option value="gas">가스요금</option>
                  <option value="taxSave">취득세절감</option>
                </select>
              </div>
            </div>
            <div class="sensitivity-table-wrap">
              <table class="sensitivity-table" id="sensitivityTable">
                <thead>
                  <tr>
                    <th>지표</th>
                    <th id="sensitivityCol0">—</th>
                    <th id="sensitivityCol1">—</th>
                    <th id="sensitivityCol2">—</th>
                    <th id="sensitivityCol3">—</th>
                    <th id="sensitivityCol4">—</th>
                  </tr>
                </thead>
                <tbody>
                  <tr><td>전력요금 절감</td><td id="sensElec0">—</td><td id="sensElec1">—</td><td id="sensElec2">—</td><td id="sensElec3">—</td><td id="sensElec4">—</td></tr>
                  <tr><td>가스요금 절감</td><td id="sensGas0">—</td><td id="sensGas1">—</td><td id="sensGas2">—</td><td id="sensGas3">—</td><td id="sensGas4">—</td></tr>
                  <tr><td>총 에너지비용 절감</td><td id="sensTotal0">—</td><td id="sensTotal1">—</td><td id="sensTotal2">—</td><td id="sensTotal3">—</td><td id="sensTotal4">—</td></tr>
                  <tr><td>간이투자회수 기간</td><td id="sensPayback0">—</td><td id="sensPayback1">—</td><td id="sensPayback2">—</td><td id="sensPayback3">—</td><td id="sensPayback4">—</td></tr>
                  <tr><td>NPV</td><td id="sensNpv0">—</td><td id="sensNpv1">—</td><td id="sensNpv2">—</td><td id="sensNpv3">—</td><td id="sensNpv4">—</td></tr>
                  <tr><td>IRR</td><td id="sensIrr0">—</td><td id="sensIrr1">—</td><td id="sensIrr2">—</td><td id="sensIrr3">—</td><td id="sensIrr4">—</td></tr>
                </tbody>
              </table>
            </div>
            <div class="sensitivity-charts">
              <div class="sensitivity-chart-box">
                <h4 class="sensitivity-chart-title">시나리오별 NPV</h4>
                <div class="sensitivity-chart-svg-wrap" id="sensitivityNpvChart"></div>
              </div>
              <div class="sensitivity-chart-box">
                <h4 class="sensitivity-chart-title">시나리오별 IRR</h4>
                <div class="sensitivity-chart-svg-wrap" id="sensitivityIrrChart"></div>
              </div>
            </div>
          </div>
        </div>

        <div id="tabPanel4" class="tab-panel ${currentTab === 4 ? "is-active" : ""}">
          <div class="home-step home-input" id="homeStepInput">
            <section class="model-card" aria-label="건물 형상">
              <div class="model-view">
                <canvas id="modelCanvas" tabindex="0" role="img" aria-label="건물 3D 형상. 좌우로 끌거나 화살표 키로 돌려 볼 수 있습니다."></canvas>
                <p class="model-empty" id="modelEmpty">gbXML 파일을 열면 건물 형상이 여기에 나타납니다.</p>
                <div class="model-top">
                  <span class="model-badge" id="modelBadge" hidden></span>
                  <span class="model-tools">
                    <button type="button" class="btn btn-mini" id="modelSampleBtn">데모</button>
                    <button type="button" class="btn btn-mini" id="modelOpenBtn">gbXML 열기</button>
                  </span>
                </div>
                <div class="model-bottom">
                  <button type="button" class="btn btn-primary btn-small" id="modelAnalyzeBtn" hidden>자동 분석</button>
                  <button type="button" class="model-summary" id="modelSummaryBtn" hidden aria-haspopup="dialog"></button>
                </div>
              </div>
              <input type="file" id="modelFile" accept=".xml,.gbxml,application/xml,text/xml" hidden />
            </section>
            <p class="home-error" id="modelError" role="alert" hidden></p>

            <div class="home-form">
              <div class="hf">
                <label for="optimizerSiteAreaM2">대지면적 <span class="unit">㎡</span></label>
                <input type="number" id="optimizerSiteAreaM2" inputmode="decimal" placeholder="직접 입력" min="0" step="0.01" />
                <input type="range" id="homeSiteRange" class="slider slider-sm" min="1" max="10" step="0.1" value="2" disabled aria-label="대지면적: 건축면적의 배수" />
                <span class="hf-sub" id="homeSiteMul">자동 분석 후 조절</span>
              </div>
              <div class="hf">
                <label for="optimizerTargetSelfSufficiency">목표 자립률 <span class="unit">%</span></label>
                <input type="number" id="optimizerTargetSelfSufficiency" inputmode="decimal" placeholder="예: 20" min="0" max="100" step="0.1" value="${inputs.optimizerTargetSelfSufficiency}" />
                <input type="range" id="homeTargetRange" class="slider slider-sm" min="0" max="100" step="1" value="${inputs.optimizerTargetSelfSufficiency || 0}" aria-label="목표 자립률 슬라이더" />
                <span class="hf-sub" id="homeTargetGrade"></span>
              </div>
              <div class="hf-stat"><span>용적률</span><output id="homeFarOut">—</output></div>
              <div class="hf-stat"><span>건폐율</span><output id="homeBcrOut">—</output></div>
              <div class="hf">
                <label for="optimizerAreaM2">연면적 <span class="unit">㎡</span></label>
                <input type="number" id="optimizerAreaM2" inputmode="decimal" placeholder="예: 10000" min="0" step="0.01" value="${inputs.areaM2 || ""}" />
              </div>
              <div class="hf">
                <label for="optimizerRoofAreaM2">옥상면적 <span class="unit">㎡</span></label>
                <input type="number" id="optimizerRoofAreaM2" inputmode="decimal" placeholder="예: 1000" min="0" step="0.01" />
              </div>
            </div>
            <p class="home-derived" id="homeDerived" aria-live="polite"></p>
            <p class="home-error" id="homeError" role="alert" hidden></p>
            <div class="home-actions">
              <button type="button" class="btn" id="homeCondBtn" aria-haspopup="dialog">상세 조건</button>
              <button type="button" id="optimizerRunBtn" class="btn btn-primary" aria-haspopup="dialog">최적값 분석</button>
            </div>
          </div>

          <div class="home-step home-result" id="homeStepResult" hidden>
            <div class="result-nav">
              <button type="button" class="app-back-btn" id="homeBackBtn">‹ 조건 수정</button>
              <span class="state-badge" id="resModeLabel"></span>
            </div>
            <div id="optimizerResult" class="optimizer-result" aria-live="polite"></div>
          </div>

          <div class="sheet" id="homeModeSheet" hidden>
            <div class="sheet-backdrop" data-sheet-close></div>
            <div class="sheet-panel" role="dialog" aria-modal="true" aria-labelledby="homeModeTitle">
              <div class="sheet-head">
                <h2 class="panel-title" id="homeModeTitle">무엇을 우선할까요?</h2>
                <button type="button" class="sheet-close" data-sheet-close>닫기</button>
              </div>
              <button type="button" class="mode-option" data-optimizer-mode="economics">
                <span class="mode-option-title">경제성 중심</span>
                <span class="mode-option-desc">지열을 먼저 채우고, 남는 양을 옥상 태양광으로 채웁니다.</span>
              </button>
              <button type="button" class="mode-option" data-optimizer-mode="investment">
                <span class="mode-option-title">초기 투자비 중심</span>
                <span class="mode-option-desc">옥상 태양광을 먼저 채우고, 남는 양을 지열로 채웁니다.</span>
              </button>
              <p class="field-hint">둘 다 부족하면 건물 외피 태양광(BAPV·BIPV)으로 채웁니다. 추천 계산식은 기존과 같습니다.</p>
            </div>
          </div>

          <div class="sheet" id="homeCondSheet" hidden>
            <div class="sheet-backdrop" data-sheet-close></div>
            <div class="sheet-panel" role="dialog" aria-modal="true" aria-labelledby="homeCondTitle">
              <div class="sheet-head">
                <h2 class="panel-title" id="homeCondTitle">상세 조건</h2>
                <button type="button" class="sheet-close" data-sheet-close>닫기</button>
              </div>
              <p class="conditions-summary" id="homeConditionSummary"></p>
              <div class="field-grid">
                <div class="field">
                  <label for="optimizerHouseholdCount">세대수 <span class="unit">(세대)</span></label>
                  <input type="number" id="optimizerHouseholdCount" inputmode="numeric" placeholder="예: 100" min="0" step="1" value="${inputs.householdCount || ""}" />
                </div>
                <div class="field">
                  <label for="homeAvgDedicatedAreaM2">평균 전용면적 <span class="unit">(㎡)</span></label>
                  <input type="number" id="homeAvgDedicatedAreaM2" inputmode="decimal" placeholder="85" min="0" step="0.01" value="${inputs.avgDedicatedAreaM2 || ""}" />
                </div>
              </div>
              <div class="field">
                <label class="check"><input type="checkbox" id="optimizerCheckDistrictHeating" ${inputs.checkDistrictHeating ? "checked" : ""}> 지역난방 공급</label>
                <p class="field-hint">지열 비공급 세대는 지역난방으로 보고 1차에너지 소요량을 계산합니다.</p>
              </div>
              <div class="field" id="homeSafetyRow" ${inputs.checkDistrictHeating ? "" : "hidden"}>
                <label for="homeSafetyFactor">1차에너지 안전율 <span class="unit">(지역난방 구역)</span></label>
                <input type="number" id="homeSafetyFactor" inputmode="decimal" placeholder="1" min="0.01" step="0.01" value="${inputs.primaryEnergySafetyFactor || ""}" />
              </div>
              <div class="field">
                <label class="check"><input type="checkbox" id="optimizerGeothermalOptimize" ${inputs.geothermalOptimize ? "checked" : ""}> 지열 최적화</label>
                <p class="field-hint">경제성 분석 기준 투자비에서 지열 비용을 절반으로 봅니다. 추가 투자비(설비비)에는 영향이 없습니다.</p>
              </div>
              <p class="field-hint">전기·가스 단가와 열수송관은 상세 메뉴(경제성분석·투자비산출)에 입력된 값을 그대로 씁니다.</p>
              <button type="button" class="btn btn-primary btn-block" data-sheet-close>확인</button>
            </div>
          </div>

          <div class="sheet" id="demoSheet" hidden>
            <div class="sheet-backdrop" data-sheet-close></div>
            <div class="sheet-panel" role="dialog" aria-modal="true" aria-labelledby="demoSheetTitle">
              <div class="sheet-head">
                <h2 class="panel-title" id="demoSheetTitle">데모 모델</h2>
                <button type="button" class="sheet-close" data-sheet-close>닫기</button>
              </div>
              <button type="button" class="mode-option demo-option" data-demo="single">
                <span class="mode-option-title">1개 동 · 20층</span>
                <span class="mode-option-desc">33평형 판상형, 층당 4세대, 옥탑(계단실·기계실) 2개, 지하주차장</span>
              </button>
              <button type="button" class="mode-option demo-option" data-demo="complex">
                <span class="mode-option-title">2개 동 단지 · 20층 + 15층</span>
                <span class="mode-option-desc">남쪽 20층 동이 북쪽 15층 동에 드리우는 그림자까지 분석합니다.</span>
              </button>
              <p class="field-hint">가상의 데모 건물입니다. 실제 건물은 ‘gbXML 열기’로 불러오세요.</p>
            </div>
          </div>

          <div class="sheet" id="modelInfoSheet" hidden>
            <div class="sheet-backdrop" data-sheet-close></div>
            <div class="sheet-panel" role="dialog" aria-modal="true" aria-labelledby="modelInfoTitle">
              <div class="sheet-head">
                <h2 class="panel-title" id="modelInfoTitle">형상 분석 결과</h2>
                <button type="button" class="sheet-close" data-sheet-close>닫기</button>
              </div>
              <p class="field-hint" id="modelSource"></p>
              <dl class="metric-list model-stats" id="modelStats"></dl>
              <ul class="model-warnings" id="modelWarnings"></ul>
            </div>
          </div>
        </div>

        <div id="tabPanel5" class="tab-panel ${currentTab === 5 ? "is-active" : ""}">
          <div class="final-report">
            <div class="final-report-main-head">
              <h2 class="final-report-main-title">최종보고서</h2>
              <button type="button" id="finalReportRefreshBtn" class="final-report-refresh-btn">강제 업데이트</button>
            </div>
            <p class="final-report-desc">투자비산출·경제성분석·민감도분석 결과를 한눈에 확인합니다.</p>

            <section class="final-report-section">
              <h3 class="final-report-section-title">1. 투자비 산출 요약</h3>
              <div class="final-report-table-wrap">
                <table class="final-report-table">
                  <tbody id="finalReportInvestmentBody"></tbody>
                </table>
              </div>
            </section>

            <section class="final-report-section">
              <h3 class="final-report-section-title">2. 경제성 분석 요약</h3>
              <div class="final-report-table-wrap">
                <table class="final-report-table final-report-table-economics">
                  <tbody id="finalReportEconomicsBody"></tbody>
                </table>
              </div>
            </section>

            <section class="final-report-section">
              <h3 class="final-report-section-title">3. 민감도 분석 요약</h3>
              <div class="final-report-table-wrap">
                <table class="final-report-table final-report-table-sensitivity">
                  <thead>
                    <tr>
                      <th>지표</th>
                      <th id="finalSensCol0">—</th>
                      <th id="finalSensCol1">—</th>
                      <th id="finalSensCol2">—</th>
                      <th id="finalSensCol3">—</th>
                      <th id="finalSensCol4">—</th>
                    </tr>
                  </thead>
                  <tbody id="finalReportSensitivityBody"></tbody>
                </table>
              </div>
              <p class="final-report-note" id="finalReportSensitivityNote">민감도 범위 및 변수는 민감도분석 탭에서 설정한 값을 사용합니다.</p>
              <div class="sensitivity-charts final-sensitivity-charts" id="finalSensitivityChartsWrap">
                <div class="sensitivity-chart-box">
                  <h4 class="sensitivity-chart-title">NPV 민감도</h4>
                  <div class="sensitivity-chart-svg-wrap" id="finalSensitivityNpvChart"></div>
                </div>
                <div class="sensitivity-chart-box">
                  <h4 class="sensitivity-chart-title">IRR 민감도</h4>
                  <div class="sensitivity-chart-svg-wrap" id="finalSensitivityIrrChart"></div>
                </div>
                <div class="final-chart-copy-row">
                  <button type="button" class="final-chart-copy-btn" id="copyChartsBtn">이미지 클립보드로 복사</button>
                </div>
              </div>
            </section>
            <div class="final-report-actions">
              <button type="button" id="finalReportPrintBtn" class="final-report-print-btn">출력</button>
              <button type="button" id="finalReportExcelBtn" class="final-report-excel-btn">엑셀</button>
            </div>
          </div>
        </div>

        <div id="tabPanel6" class="tab-panel ${currentTab === 6 ? "is-active" : ""}">
          <p class="home-lead">간이계산기: 단위 환산과 개략 단가를 확인합니다. 다른 입력값에는 영향을 주지 않습니다.</p>
          <div class="calc-section">
            <h3 class="calc-title">지열 단위 변환</h3>
            <div class="calc-row">
              <label for="calcGeoKw">지열 용량 <span class="unit">(kW)</span></label>
              <input type="number" id="calcGeoKw" placeholder="예: 100" min="0" step="0.01" />
              <span class="calc-result">→ USRT: <span id="calcGeoUsrt">—</span></span>
            </div>
          </div>
          <div class="calc-section">
            <h3 class="calc-title">지열 개략 투자비</h3>
            <div class="calc-row">
              <label for="calcGeoCostKw">지열 용량 <span class="unit">(kW)</span></label>
              <input type="number" id="calcGeoCostKw" placeholder="예: 50" min="0" step="0.01" />
              <span class="calc-result">→ 투자비: <span id="calcGeoCost">—</span></span>
            </div>
          </div>
          <div class="calc-section">
            <h3 class="calc-title">면적당 태양광 용량</h3>
            <p class="calc-desc">1 m²당 100 W 기준</p>
            <div class="calc-row">
              <label for="calcSolarAreaM2">면적 <span class="unit">(m²)</span></label>
              <input type="number" id="calcSolarAreaM2" placeholder="예: 100" min="0" step="0.01" />
              <span class="calc-result">→ <span id="calcSolarKwp">—</span> kW</span>
            </div>
          </div>
          <div class="calc-section">
            <h3 class="calc-title">옥상 최대 설치 용량</h3>
            <p class="calc-desc">옥상면적 × 70% × 100 W</p>
            <div class="calc-row">
              <label for="calcRoofAreaM2">옥상면적 <span class="unit">(m²)</span></label>
              <input type="number" id="calcRoofAreaM2" placeholder="예: 500" min="0" step="0.01" />
              <span class="calc-result">→ 최대 <span id="calcRoofKwp">—</span> kW</span>
            </div>
          </div>
          <div class="calc-section">
            <h3 class="calc-title">태양광 개략 투자비</h3>
            <div class="calc-row">
              <label for="calcPvCostKwp">태양광 용량 <span class="unit">(kW)</span></label>
              <input type="number" id="calcPvCostKwp" placeholder="예: 100" min="0" step="0.01" />
              <span class="calc-result">→ 투자비: <span id="calcPvCost">—</span></span>
            </div>
          </div>
        </div>

        <div id="tabPanel7" class="tab-panel ${currentTab === 7 ? "is-active" : ""}">
          <div class="save-slot-frame">
            <section class="panel">
              <h2 class="panel-title">불러오기</h2>
              <p class="field-hint">진하게 표시된 슬롯에 저장된 값이 있습니다. 누르면 상세 분석 입력값을 불러옵니다.</p>
              <div class="slot-buttons" aria-label="저장 슬롯 불러오기">
                ${[1,2,3,4,5,6,7,8,9,10].map(function(n) { return "<button type=\"button\" class=\"slot-btn\" data-slot=\"" + n + "\" aria-label=\"슬롯 " + n + " 불러오기\">" + n + "</button>"; }).join("")}
              </div>
            </section>
            <section class="panel">
              <h2 class="panel-title">현재 입력 저장</h2>
              <p class="field-hint">상세 분석에 반영된 값만 저장됩니다. 간이 분석의 대지·옥상면적, 용적률과 슬라이더 미리보기 값은 저장되지 않습니다.</p>
              <div class="save-row">
                <label class="save-row-label" for="saveSlotTab1">저장 슬롯</label>
                <select id="saveSlotTab1" class="save-slot-select" aria-label="저장 슬롯">
                  ${[1,2,3,4,5,6,7,8,9,10].map(function(n) { return "<option value=\"" + n + "\">" + n + "</option>"; }).join("")}
                </select>
                <button type="button" id="saveBtnTab1" class="btn btn-primary save-submit-btn">저장</button>
                <button type="button" id="saveDeleteBtn1" class="btn save-delete-btn">삭제</button>
              </div>
            </section>
            <section class="panel">
              <h2 class="panel-title">개발자 프리셋</h2>
              <div class="developer-slot-buttons" aria-label="개발자 프리셋">
                ${[1,2,3,4,5,6,7,8,9,10].map(function(n) { return "<button type=\"button\" class=\"dev-slot-btn\" data-dev-slot=\"" + n + "\" aria-label=\"개발자 슬롯 " + n + "\">" + n + "</button>"; }).join("")}
              </div>
            </section>
          </div>
        </div>
      </div>
    `;

    app.querySelectorAll(".tab-btn").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var tab = parseInt(btn.getAttribute("data-tab"), 10);
        showTab(tab);
      });
    });
    bindAppMenu();

    var tab2Ids = ["smpWonPerKwh", "gasWonPerMj"];
    tab2Ids.forEach(function (id) {
      var el = document.getElementById(id);
      if (el) {
        el.addEventListener("input", function () {
          inputs[id] = el.value;
          updateGasWonPerKwh();
          updateEnergyCosts();
        });
        el.addEventListener("change", function () {
          inputs[id] = el.value;
          updateGasWonPerKwh();
          updateEnergyCosts();
        });
      }
    });

    var geoOptEl = document.getElementById("geothermalOptimize");
    if (geoOptEl) {
      geoOptEl.addEventListener("change", function () {
        inputs.geothermalOptimize = geoOptEl.checked;
        updateTotalEnergyFacilityCost();
      });
    }

    var ids = [
      "areaM2", "householdCount", "avgDedicatedAreaM2", "primaryEnergySafetyFactor",
      "geothermalCapacityKw", "solarPvKwp", "solarBapvKwp", "solarBipvKwp",
      "pipeLength100A", "pipeLength150A", "pipeLength200A", "pipeLength250A",
      "pipeLength300A", "pipeLength350A", "pipeLength400A"
    ];
    ids.forEach(function (id) {
      var el = document.getElementById(id);
      if (el) {
        el.addEventListener("input", function () {
          inputs[id] = el.value;
          updateAreaPyeong();
          updateConstructionCost();
          updateGeothermalHouseholds();
          updatePrimaryEnergyRequired();
          updatePrimaryEnergyProduction();
          updateSelfSufficiencyRate();
          updateAcquisitionTaxSave();
          updateAllCosts();
          updateGasAndElectricityUsage();
          updateEnergyCosts();
        });
        el.addEventListener("change", function () {
          inputs[id] = el.value;
          updateAreaPyeong();
          updateConstructionCost();
          updateGeothermalHouseholds();
          updatePrimaryEnergyRequired();
          updatePrimaryEnergyProduction();
          updateSelfSufficiencyRate();
          updateAcquisitionTaxSave();
          updateAllCosts();
          updateGasAndElectricityUsage();
          updateEnergyCosts();
        });
      }
    });
    ["100A", "150A", "200A", "250A", "300A", "350A", "400A"].forEach(function (suffix) {
      var id = "pipeCheck" + suffix;
      var rowId = "pipeRow" + suffix;
      var lengthId = "pipeLength" + suffix;
      var el = document.getElementById(id);
      if (el) {
        el.addEventListener("change", function () {
          inputs[id] = el.checked;
          if (!el.checked) {
            inputs[lengthId] = "";
            var inputEl = document.getElementById(lengthId);
            if (inputEl) inputEl.value = "";
          }
          var row = document.getElementById(rowId);
          if (row) row.style.display = el.checked ? "block" : "none";
          updateAllCosts();
          updateTotalEnergyFacilityCost();
          updateCostAfterAcquisitionTaxSave();
        });
      }
    });

    [["checkGeothermal", "renewableRowGeothermal", "geothermalCapacityKw"], ["checkPv", "renewableRowPv", "solarPvKwp"], ["checkBapv", "renewableRowBapv", "solarBapvKwp"], ["checkBipv", "renewableRowBipv", "solarBipvKwp"]].forEach(function (arr) {
      var checkId = arr[0];
      var rowId = arr[1];
      var inputId = arr[2];
      var el = document.getElementById(checkId);
      if (el) {
        el.addEventListener("change", function () {
          inputs[checkId] = el.checked;
          if (!el.checked) {
            inputs[inputId] = "";
            var inputEl = document.getElementById(inputId);
            if (inputEl) inputEl.value = "";
          }
          var row = document.getElementById(rowId);
          if (row) row.style.display = el.checked ? "block" : "none";
          updateGeothermalHouseholds();
          updatePrimaryEnergyProduction();
          updateSelfSufficiencyRate();
          updateAcquisitionTaxSave();
          updateAllCosts();
          updateCostAfterAcquisitionTaxSave();
        });
      }
    });

    var checkDistrictEl = document.getElementById("checkDistrictHeating");
    if (checkDistrictEl) {
      checkDistrictEl.addEventListener("change", function () {
        inputs.checkDistrictHeating = checkDistrictEl.checked;
        updateGeothermalHouseholds();
        updatePrimaryEnergyRequired();
        updateSelfSufficiencyRate();
        updateReportGrade();
        updateAcquisitionTaxSave();
      });
    }

    var popover = document.getElementById("help-popover");
    if (!popover) {
      popover = document.createElement("div");
      popover.id = "help-popover";
      popover.className = "help-popover";
      document.body.appendChild(popover);
    }
    var openForBtn = null;
    function closePopover() {
      popover.classList.remove("is-open");
      openForBtn = null;
      document.removeEventListener("click", closeOnClickOutside);
    }
    function closeOnClickOutside(e) {
      if (popover.contains(e.target) || (e.target && e.target.closest && e.target.closest(".help-btn"))) return;
      closePopover();
    }
    app.querySelectorAll(".help-btn").forEach(function (btn) {
      btn.addEventListener("click", function (e) {
        e.stopPropagation();
        var key = btn.getAttribute("data-help");
        var text = getHelpText(key);
        if (!text) return;
        if (openForBtn === btn) {
          closePopover();
          return;
        }
        openForBtn = btn;
        popover.textContent = text;
        popover.classList.add("is-open");
        var rect = btn.getBoundingClientRect();
        var popoverWidth = 280;
        var gap = 8;
        var left = rect.right + gap;
        if (left + popoverWidth > window.innerWidth - 12) {
          left = Math.max(12, rect.left - popoverWidth - gap);
        }
        popover.style.left = left + "px";
        popover.style.top = rect.top + "px";
        setTimeout(function () {
          document.addEventListener("click", closeOnClickOutside);
        }, 0);
      });
    });

    bindSlotAndSaveButtons();

    bindCalcInputs();
    bindSensitivityInputs();
    bindOptimizerInputs();
    var refreshBtn = document.getElementById("finalReportRefreshBtn");
    if (refreshBtn) {
      refreshBtn.addEventListener("click", function () {
        syncInputsFromDom();
        refreshAll();
      });
    }
    var printBtn = document.getElementById("finalReportPrintBtn");
    if (printBtn) printBtn.addEventListener("click", openReportPrintWindow);
    var excelBtn = document.getElementById("finalReportExcelBtn");
    if (excelBtn) excelBtn.addEventListener("click", downloadFinalReportExcel);

    refreshAll();
  }

  function bindCalcInputs() {
    var geoKwEl = document.getElementById("calcGeoKw");
    var geoCostKwEl = document.getElementById("calcGeoCostKw");
    var solarAreaEl = document.getElementById("calcSolarAreaM2");
    var roofAreaEl = document.getElementById("calcRoofAreaM2");
    var pvCostKwpEl = document.getElementById("calcPvCostKwp");
    function updateAllCalcs() {
      updateCalcGeo();
      updateCalcGeoCost();
      updateCalcSolar();
      updateCalcRoof();
      updateCalcPvCost();
    }
    if (geoKwEl) {
      geoKwEl.addEventListener("input", updateAllCalcs);
      geoKwEl.addEventListener("change", updateAllCalcs);
    }
    if (geoCostKwEl) {
      geoCostKwEl.addEventListener("input", updateAllCalcs);
      geoCostKwEl.addEventListener("change", updateAllCalcs);
    }
    if (solarAreaEl) {
      solarAreaEl.addEventListener("input", updateAllCalcs);
      solarAreaEl.addEventListener("change", updateAllCalcs);
    }
    if (roofAreaEl) {
      roofAreaEl.addEventListener("input", updateAllCalcs);
      roofAreaEl.addEventListener("change", updateAllCalcs);
    }
    if (pvCostKwpEl) {
      pvCostKwpEl.addEventListener("input", updateAllCalcs);
      pvCostKwpEl.addEventListener("change", updateAllCalcs);
    }
    updateAllCalcs();
  }

  function bindSensitivityInputs() {
    var rangeEl = document.getElementById("sensitivityRange");
    var varEl = document.getElementById("sensitivityVariable");
    function update() {
      updateSensitivityTable();
    }
    if (rangeEl) {
      rangeEl.addEventListener("input", update);
      rangeEl.addEventListener("change", update);
    }
    if (varEl) {
      varEl.addEventListener("change", update);
    }
    updateSensitivityTable();
  }

  /** 탭 전환. 기존 탭별 갱신 동작(민감도·보고서)은 그대로 유지 */
  function showTab(tab) {
    if (!TAB_TITLES[tab]) return;
    currentTab = tab;
    app.querySelectorAll(".tab-btn").forEach(function (b) {
      var on = parseInt(b.getAttribute("data-tab"), 10) === tab;
      b.classList.toggle("is-active", on);
      if (on) b.setAttribute("aria-current", "page"); else b.removeAttribute("aria-current");
    });
    app.querySelectorAll(".tab-panel").forEach(function (p) { p.classList.remove("is-active"); });
    var panel = document.getElementById("tabPanel" + tab);
    if (panel) panel.classList.add("is-active");
    var titleEl = document.getElementById("appPageTitle");
    if (titleEl) titleEl.textContent = TAB_TITLES[tab];
    var backRow = document.getElementById("appBackRow");
    if (backRow) backRow.hidden = tab === 4;
    closeAppMenu();
    if (tab === 3) updateSensitivityTable();
    if (tab === 4) {
      syncHomeFromInputs(false);
      refreshHomePreview();
      var resStep = document.getElementById("homeStepResult");
      showHomeStep(resStep && !resStep.hidden ? "result" : "input");
    } else {
      document.body.classList.remove("home-one");
      closeSheet();
    }
    if (tab === 5) updateFinalReport();
    window.scrollTo(0, 0);
  }

  function closeAppMenu() {
    var menu = document.getElementById("appMenu");
    var btn = document.getElementById("appMenuBtn");
    if (menu) menu.hidden = true;
    if (btn) {
      btn.setAttribute("aria-expanded", "false");
      btn.textContent = "메뉴";
    }
    document.body.classList.remove("menu-open");
  }

  function bindAppMenu() {
    var menu = document.getElementById("appMenu");
    var btn = document.getElementById("appMenuBtn");
    if (!menu || !btn) return;
    btn.addEventListener("click", function (e) {
      e.stopPropagation();
      if (menu.hidden) {
        menu.hidden = false;
        btn.setAttribute("aria-expanded", "true");
        btn.textContent = "닫기";
        document.body.classList.add("menu-open");
        var active = menu.querySelector(".tab-btn.is-active") || menu.querySelector(".tab-btn");
        if (active) active.focus();
      } else {
        closeAppMenu();
      }
    });
    document.addEventListener("click", function (e) {
      if (menu.hidden) return;
      if (menu.contains(e.target) || btn.contains(e.target)) return;
      closeAppMenu();
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && !menu.hidden) {
        closeAppMenu();
        btn.focus();
      }
    });
  }

  /* ───────── 간이 분석(홈) ─────────
   * 홈 입력칸은 상세 입력(inputs)과 분리된 임시 조건이다. '상세 분석에 반영'을 누를 때만
   * inputs·DOM에 쓴다. 추천 계산과 슬라이더 미리보기는 withScenarioInputs로 inputs를
   * 잠시 바꿔 기존 계산 함수를 호출한 뒤 원래 값으로 되돌린다. */

  /** 홈 필드 ↔ inputs 키. 상세 탭에서 값이 바뀌면 홈을 열 때 따라온다. */
  var HOME_SYNC_FIELDS = [
    ["optimizerAreaM2", "areaM2"],
    ["optimizerHouseholdCount", "householdCount"],
    ["homeAvgDedicatedAreaM2", "avgDedicatedAreaM2"],
    ["homeSafetyFactor", "primaryEnergySafetyFactor"],
    ["optimizerCheckDistrictHeating", "checkDistrictHeating"],
    ["optimizerGeothermalOptimize", "geothermalOptimize"]
  ];
  var homeLastSynced = {};
  var homeRec = null;
  var homePreview = null;

  /** 미리보기 슬라이더 범위용: 1차에너지 생산 계수(kWh/yr per kW·kWp). calcPrimaryEnergyProduction과 같은 값 */
  var SLIDER_GEO_KWH_PER_KW = 638;
  var SLIDER_PV_KWH_PER_KWP = 2000;
  /** 태양광 면적 환산: 간이계산기와 같은 1㎡당 100W(0.1 kWp/㎡), 옥상 설치 가능 비율 70% */
  var PV_KWP_PER_M2 = 0.1;
  var ROOF_USABLE_RATIO = 0.7;

  function syncHomeFromInputs(force) {
    HOME_SYNC_FIELDS.forEach(function (pair) {
      var el = document.getElementById(pair[0]);
      if (!el) return;
      var v = inputs[pair[1]];
      var key = el.type === "checkbox" ? String(!!v) : (v == null ? "" : String(v));
      if (!force && homeLastSynced[pair[0]] === key) return;
      homeLastSynced[pair[0]] = key;
      if (el.type === "checkbox") el.checked = !!v;
      else el.value = v == null ? "" : v;
    });
    syncModeButtons();
    syncTargetSlider();
    updateSafetyRowVisibility();
    updateHomeConditionSummary();
    recalcRatios();
    updateHomeDerived();
    updateHomeStale();
  }

  function syncModeButtons() {
    app.querySelectorAll(".mode-option").forEach(function (b) {
      b.classList.toggle("is-active", b.getAttribute("data-optimizer-mode") === inputs.optimizerMode);
    });
  }

  function syncTargetSlider() {
    var targetEl = document.getElementById("optimizerTargetSelfSufficiency");
    var rangeEl = document.getElementById("homeTargetRange");
    if (!targetEl || !rangeEl) return;
    var v = parseFloat(targetEl.value, 10);
    rangeEl.value = Number.isFinite(v) ? Math.min(100, Math.max(0, v)) : 0;
    rangeEl.classList.toggle("is-empty", !Number.isFinite(v));
    setSliderFill(rangeEl);
    updateTargetGrade();
  }

  function setSliderFill(rangeEl) {
    var min = parseFloat(rangeEl.min) || 0;
    var max = parseFloat(rangeEl.max) || 100;
    var val = parseFloat(rangeEl.value) || 0;
    var pct = max > min ? ((val - min) / (max - min)) * 100 : 0;
    rangeEl.style.setProperty("--fill", Math.max(0, Math.min(100, pct)) + "%");
  }

  function updateSafetyRowVisibility() {
    var check = document.getElementById("optimizerCheckDistrictHeating");
    var row = document.getElementById("homeSafetyRow");
    if (check && row) row.hidden = !check.checked;
  }

  function fmtNum(n, maxDigits) {
    if (!Number.isFinite(n)) return "—";
    return n.toLocaleString("ko-KR", { maximumFractionDigits: maxDigits == null ? 1 : maxDigits });
  }

  /** 금액을 억/만 원 단위로 (숫자·단위 분리 반환) */
  function formatEok(n) {
    if (!Number.isFinite(n)) return { num: "—", unit: "" };
    var abs = Math.abs(n);
    var sign = n < 0 ? "-" : "";
    if (abs >= 1e8) {
      var eok = abs / 1e8;
      var digits = eok >= 100 ? 1 : (eok >= 10 ? 2 : 3);
      return { num: sign + eok.toLocaleString("ko-KR", { maximumFractionDigits: digits }), unit: "억 원" };
    }
    if (abs >= 1e4) return { num: sign + Math.round(abs / 1e4).toLocaleString("ko-KR"), unit: "만 원" };
    return { num: sign + Math.round(abs).toLocaleString("ko-KR"), unit: "원" };
  }

  function eokText(n) {
    var f = formatEok(n);
    return f.num + f.unit;
  }

  function nowrap(text) {
    return "<span class=\"nowrap\">" + text + "</span>";
  }

  function updateHomeConditionSummary() {
    var el = document.getElementById("homeConditionSummary");
    if (!el) return;
    var hh = document.getElementById("optimizerHouseholdCount");
    var district = document.getElementById("optimizerCheckDistrictHeating");
    var geoOpt = document.getElementById("optimizerGeothermalOptimize");
    var parts = [];
    parts.push(hh && hh.value !== "" ? "세대수 " + fmtNum(parseFloat(hh.value, 10), 0) : "세대수 미입력");
    parts.push(district && district.checked ? "지역난방" : "지역난방 없음");
    parts.push(inputs.optimizerMode === "economics" ? "경제성 중심" : "초기투자비 중심");
    if (geoOpt && geoOpt.checked) parts.push("지열 최적화");
    el.innerHTML = parts.map(nowrap).join(" · ");
  }

  function readHomeNumber(id) {
    var el = document.getElementById(id);
    if (!el || el.value === "") return NaN;
    return parseFloat(el.value, 10);
  }

  /* 형상 분석에서 얻은 값
   * below: 연면적에 들어 있는 지하 면적. 용적률은 지상 연면적으로 본다.
   * footprint: 건축면적. 건폐율과 대지면적 슬라이더(건축면적의 1~10배)에 쓴다. */
  var homeRatio = { below: 0, footprint: NaN };
  var SITE_MUL_MIN = 1;
  var SITE_MUL_MAX = 10;
  var SITE_MUL_DEFAULT = 2;

  /** 현재 건축면적(㎡): 형상 분석값 */
  function getHomeFootprint() {
    return Number.isFinite(homeRatio.footprint) && homeRatio.footprint > 0 ? homeRatio.footprint : NaN;
  }

  /** 용적률·건폐율은 입력하지 않고 대지면적·연면적·건축면적에서 계산만 한다 */
  function recalcRatios() {
    var site = readHomeNumber("optimizerSiteAreaM2");
    var hasSite = Number.isFinite(site) && site > 0;
    var area = readHomeNumber("optimizerAreaM2");
    var below = homeRatio.below || 0;
    var fp = getHomeFootprint();
    setText("homeFarOut", hasSite && Number.isFinite(area) && area > 0 ? fmtNum(Math.max(0, area - below) / site * 100, 1) + "%" : "—");
    setText("homeBcrOut", hasSite && Number.isFinite(fp) ? fmtNum(fp / site * 100, 1) + "%" : "—");
    syncSiteSlider();
  }

  function syncSiteSlider() {
    var range = document.getElementById("homeSiteRange");
    var sub = document.getElementById("homeSiteMul");
    if (!range) return;
    var fp = getHomeFootprint();
    var site = readHomeNumber("optimizerSiteAreaM2");
    range.disabled = !Number.isFinite(fp);
    if (!Number.isFinite(fp)) {
      range.value = String(SITE_MUL_DEFAULT);
      range.classList.add("is-empty");
      setSliderFill(range);
      if (sub) sub.textContent = "자동 분석 후 조절";
      return;
    }
    var mul = Number.isFinite(site) && site > 0 ? site / fp : NaN;
    range.classList.toggle("is-empty", !Number.isFinite(mul));
    if (Number.isFinite(mul)) range.value = String(Math.min(SITE_MUL_MAX, Math.max(SITE_MUL_MIN, mul)));
    setSliderFill(range);
    if (sub) {
      if (!Number.isFinite(mul)) sub.textContent = "건축면적 ×1~10";
      else if (mul < SITE_MUL_MIN - 1e-9) sub.textContent = "⚠ 건축면적보다 작음";
      else sub.textContent = "건축면적 ×" + fmtNum(mul, 1);
    }
  }

  function updateHomeDerived() {
    var el = document.getElementById("homeDerived");
    if (!el) return;
    var fp = getHomeFootprint();
    var parts = [];
    if (Number.isFinite(fp)) parts.push("건축면적 ≈ " + nowrap(fmtNum(fp, 0) + "㎡"));
    if (homeRatio.below > 0) parts.push("연면적에 지하 " + nowrap(fmtNum(homeRatio.below, 0) + "㎡") + " 포함(용적률 제외)");
    if (!parts.length) parts.push("용적률·건폐율은 대지면적으로 자동 계산합니다. 건폐율은 형상 자동 분석 후 나옵니다.");
    el.innerHTML = parts.join(" · ");
  }

  function updateTargetGrade() {
    var el = document.getElementById("homeTargetGrade");
    if (!el) return;
    var v = readHomeNumber("optimizerTargetSelfSufficiency");
    if (!Number.isFinite(v)) { el.textContent = "0~100%"; return; }
    var g = getGradeFromSelfSufficiency(v);
    el.textContent = g ? "ZEB " + g + "등급 수준" : "ZEB 등급 미만";
  }

  /** 홈 입력칸에서 추천 계산 조건을 읽는다. 해석 방식은 기존 runOptimizer와 같다. */
  function getHomeConditions() {
    var roofVal = readHomeNumber("optimizerRoofAreaM2");
    var siteVal = readHomeNumber("optimizerSiteAreaM2");
    if (!Number.isFinite(roofVal) || roofVal < 0) roofVal = 0;
    if (!Number.isFinite(siteVal) || siteVal < 0) siteVal = 0;
    var householdVal = document.getElementById("optimizerHouseholdCount").value;
    var householdNum = householdVal === "" ? 0 : parseFloat(householdVal, 10);
    if (!Number.isFinite(householdNum) || householdNum < 0) householdNum = 0;
    var avgEl = document.getElementById("homeAvgDedicatedAreaM2");
    var safetyEl = document.getElementById("homeSafetyFactor");
    var districtEl = document.getElementById("optimizerCheckDistrictHeating");
    var geoOptEl = document.getElementById("optimizerGeothermalOptimize");
    return {
      target: readHomeNumber("optimizerTargetSelfSufficiency"),
      area: readHomeNumber("optimizerAreaM2"),
      roof: roofVal,
      site: siteVal,
      households: householdNum,
      avgArea: avgEl ? avgEl.value : inputs.avgDedicatedAreaM2,
      safety: safetyEl ? safetyEl.value : inputs.primaryEnergySafetyFactor,
      district: districtEl ? !!districtEl.checked : !!inputs.checkDistrictHeating,
      geoOpt: geoOptEl ? !!geoOptEl.checked : !!inputs.geothermalOptimize,
      mode: inputs.optimizerMode
    };
  }

  function sameConditions(a, b) {
    if (!a || !b) return false;
    var keys = ["target", "area", "roof", "site", "households", "avgArea", "safety", "district", "geoOpt", "mode"];
    for (var i = 0; i < keys.length; i++) {
      var x = a[keys[i]];
      var y = b[keys[i]];
      if (typeof x === "number" && typeof y === "number" && isNaN(x) && isNaN(y)) continue;
      if (String(x) !== String(y)) return false;
    }
    return true;
  }

  /** inputs를 잠시 시나리오 값으로 바꿔 fn을 실행하고 반드시 원래대로 되돌린다 */
  function withScenarioInputs(cond, caps, fn) {
    var saved = {};
    var k;
    for (k in inputs) {
      if (inputs.hasOwnProperty(k)) saved[k] = inputs[k];
    }
    try {
      inputs.areaM2 = cond.area;
      inputs.householdCount = cond.households;
      inputs.avgDedicatedAreaM2 = cond.avgArea;
      inputs.primaryEnergySafetyFactor = cond.safety;
      inputs.checkDistrictHeating = cond.district;
      inputs.geothermalOptimize = cond.geoOpt;
      inputs.optimizerMode = cond.mode;
      if (caps) {
        inputs.geothermalCapacityKw = caps.geo;
        inputs.solarPvKwp = caps.pv;
        inputs.solarBapvKwp = caps.bapv;
        inputs.solarBipvKwp = caps.bipv;
      }
      return fn();
    } finally {
      for (k in inputs) {
        if (inputs.hasOwnProperty(k) && !saved.hasOwnProperty(k)) delete inputs[k];
      }
      for (k in saved) {
        if (saved.hasOwnProperty(k)) inputs[k] = saved[k];
      }
    }
  }

  /** 주어진 조건·용량에 대해 상세 분석(투자비산출·경제성분석)과 같은 계산 함수로 지표를 구한다 */
  function evaluateScenario(cond, caps) {
    return withScenarioInputs(cond, caps, function () {
      var totalCost = getTotalEnergyFacilityCost(false, false);
      var econCost = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
      var taxSave = getAcquisitionTaxSaveAmount();
      var annualSave = getTotalEnergyCostSaveAmount();
      var proj = getProjectionDataFromParams(econCost, taxSave, annualSave);
      var equipmentCost = (parseFloat(caps.geo) || 0) * GEOTHERMAL_WON_PER_KW +
        (parseFloat(caps.pv) || 0) * PV_WON_PER_KW +
        (parseFloat(caps.bapv) || 0) * BAPV_WON_PER_KW +
        (parseFloat(caps.bipv) || 0) * BIPV_WON_PER_KW;
      return {
        rate: getSelfSufficiencyRate(),
        production: calcPrimaryEnergyProduction(),
        required: getPrimaryEnergyRequired(),
        totalCost: totalCost,
        pipeCost: totalCost - equipmentCost,
        econCost: econCost,
        taxSave: taxSave,
        costAfterTax: Number.isFinite(totalCost) ? Math.max(0, totalCost - (taxSave || 0)) : NaN,
        annualSave: annualSave,
        npv: calcNPV(proj.cashFlows, DISCOUNT_RATE),
        irr: calcIRR(proj.cashFlows)
      };
    });
  }

  function bindOptimizerInputs() {
    var targetEl = document.getElementById("optimizerTargetSelfSufficiency");
    if (targetEl) {
      ["input", "change"].forEach(function (ev) {
        targetEl.addEventListener(ev, function () {
          inputs.optimizerTargetSelfSufficiency = targetEl.value;
          syncTargetSlider();
          updateHomeStale();
        });
      });
    }
    var targetRange = document.getElementById("homeTargetRange");
    if (targetRange && targetEl) {
      targetRange.addEventListener("input", function () {
        targetEl.value = targetRange.value;
        inputs.optimizerTargetSelfSufficiency = targetEl.value;
        syncTargetSlider();
        updateHomeStale();
      });
    }
    /* 용적률·건폐율은 계산만 한다 */
    bindHomeField("optimizerSiteAreaM2", recalcRatios);
    bindHomeField("optimizerAreaM2", recalcRatios);
    var siteRange = document.getElementById("homeSiteRange");
    if (siteRange) {
      siteRange.addEventListener("input", function () {
        var fp = getHomeFootprint();
        var siteEl = document.getElementById("optimizerSiteAreaM2");
        if (!Number.isFinite(fp) || !siteEl) return;
        siteEl.value = String(Math.round(fp * parseFloat(siteRange.value)));
        recalcRatios();
        updateHomeDerived();
        updateHomeStale();
      });
    }
    bindHomeField("optimizerRoofAreaM2", null);
    ["optimizerHouseholdCount", "homeAvgDedicatedAreaM2", "homeSafetyFactor"].forEach(function (id) {
      bindHomeField(id, null);
    });
    ["optimizerCheckDistrictHeating", "optimizerGeothermalOptimize"].forEach(function (id) {
      var el = document.getElementById(id);
      if (!el) return;
      el.addEventListener("change", function () {
        updateSafetyRowVisibility();
        updateHomeConditionSummary();
        updateHomeStale();
      });
    });
    app.querySelectorAll(".mode-option").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var mode = btn.getAttribute("data-optimizer-mode");
        if (mode !== "investment" && mode !== "economics") return;
        inputs.optimizerMode = mode;
        syncModeButtons();
        updateHomeConditionSummary();
        closeSheet();
        runOptimizer();
      });
    });
    var runBtn = document.getElementById("optimizerRunBtn");
    if (runBtn) {
      runBtn.addEventListener("click", function () {
        var err = precheckHomeConditions();
        if (err) {
          showHomeError(err.error, err.field);
          return;
        }
        showHomeError("");
        openSheet("homeModeSheet", runBtn);
      });
    }
    var condBtn = document.getElementById("homeCondBtn");
    if (condBtn) condBtn.addEventListener("click", function () { openSheet("homeCondSheet", condBtn); });
    var backBtn = document.getElementById("homeBackBtn");
    if (backBtn) backBtn.addEventListener("click", function () { showHomeStep("input"); });
    app.querySelectorAll("[data-sheet-close]").forEach(function (el) {
      el.addEventListener("click", closeSheet);
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && openSheetEl) closeSheet();
    });
    bindModelPanel();
    syncHomeFromInputs(true);
    if (currentTab === 4) showHomeStep("input");
  }

  function bindHomeField(id, onInput) {
    var el = document.getElementById(id);
    if (!el) return;
    el.addEventListener("input", function () {
      if (onInput) onInput();
      updateHomeDerived();
      updateHomeConditionSummary();
      updateHomeStale();
    });
  }

  /* ───────── 홈 화면 단계·시트 ───────── */
  var openSheetEl = null;
  var sheetReturnFocus = null;

  function openSheet(id, returnFocus) {
    closeSheet();
    var el = document.getElementById(id);
    if (!el) return;
    el.hidden = false;
    openSheetEl = el;
    sheetReturnFocus = returnFocus || null;
    document.body.classList.add("sheet-open");
    var first = el.querySelector(".mode-option, .sheet-panel input, .sheet-close");
    if (first) first.focus({ preventScroll: true });
  }

  function closeSheet() {
    if (!openSheetEl) return;
    openSheetEl.hidden = true;
    openSheetEl = null;
    document.body.classList.remove("sheet-open");
    if (sheetReturnFocus && document.body.contains(sheetReturnFocus)) sheetReturnFocus.focus({ preventScroll: true });
    sheetReturnFocus = null;
  }

  function showHomeStep(step) {
    var a = document.getElementById("homeStepInput");
    var b = document.getElementById("homeStepResult");
    var toResult = step === "result" && !!homeRec;
    if (a) a.hidden = toResult;
    if (b) b.hidden = !toResult;
    document.body.classList.toggle("home-one", !toResult && currentTab === 4);
    var titleEl = document.getElementById("appPageTitle");
    if (titleEl && currentTab === 4) titleEl.textContent = toResult ? "설치 계획" : TAB_TITLES[4];
    if (modelViewer) modelViewer.redraw();
    window.scrollTo(0, 0);
  }

  /** 모드 선택 전에 입력 오류를 먼저 알려 준다 (findRecommendation의 앞부분 검사와 같은 조건) */
  function precheckHomeConditions() {
    var c = getHomeConditions();
    if (!Number.isFinite(c.target) || c.target < 0 || c.target > 100) return { error: "목표 자립률을 0~100 사이 숫자로 입력해 주세요.", field: "optimizerTargetSelfSufficiency" };
    if (!Number.isFinite(c.area) || c.area <= 0) return { error: "연면적을 입력하거나 건물 형상을 자동 분석해 주세요.", field: "optimizerAreaM2" };
    return null;
  }

  /* ───────── 건물 형상(gbXML) ─────────
   * 형상에서 구한 값은 '자동 분석'을 눌렀을 때만 홈 입력칸에 들어간다.
   * 모델은 저장 슬롯에 들어가지 않는다(저장 형식 유지). */
  var modelViewer = null;
  var homeModel = null;
  var DEMO_MODELS = {
    single: { url: "samples/demo-apartment-33py-20f.xml", label: "데모: 33평형 공동주택 1개 동 20층(가상)" },
    complex: { url: "samples/demo-complex-2dong.xml", label: "데모: 33평형 단지 2개 동 20층·15층(가상)" }
  };

  function bindModelPanel() {
    var canvas = document.getElementById("modelCanvas");
    if (!canvas || !window.SEViewer3D || !window.SEGbxml) return;
    modelViewer = window.SEViewer3D.create(canvas);
    var fileEl = document.getElementById("modelFile");
    var openBtn = document.getElementById("modelOpenBtn");
    if (openBtn && fileEl) openBtn.addEventListener("click", function () { fileEl.click(); });
    if (fileEl) {
      fileEl.addEventListener("change", function () {
        var f = fileEl.files && fileEl.files[0];
        if (!f) return;
        var reader = new FileReader();
        reader.onload = function () { loadModelText(window.SEGbxml.decode(reader.result), f.name, false); };
        reader.onerror = function () { showModelError("파일을 읽지 못했습니다."); };
        reader.readAsArrayBuffer(f);
        fileEl.value = "";
      });
    }
    var demoBtn = document.getElementById("modelSampleBtn");
    if (demoBtn) demoBtn.addEventListener("click", function () { openSheet("demoSheet", demoBtn); });
    app.querySelectorAll(".demo-option").forEach(function (b) {
      b.addEventListener("click", function () {
        closeSheet();
        loadDemoModel(b.getAttribute("data-demo"));
      });
    });
    var analyzeBtn = document.getElementById("modelAnalyzeBtn");
    if (analyzeBtn) analyzeBtn.addEventListener("click", analyzeModel);
    var summaryBtn = document.getElementById("modelSummaryBtn");
    if (summaryBtn) summaryBtn.addEventListener("click", function () { openSheet("modelInfoSheet", summaryBtn); });
    loadDemoModel();
  }

  function loadDemoModel(which) {
    if (typeof fetch === "undefined") return;
    var demo = DEMO_MODELS[which] || DEMO_MODELS.single;
    fetch(demo.url)
      .then(function (res) {
        if (!res.ok) throw new Error("데모 모델을 불러오지 못했습니다.");
        return res.arrayBuffer();
      })
      .then(function (buf) { loadModelText(window.SEGbxml.decode(buf), demo.label, true); })
      .catch(function () { showModelError("데모 모델을 불러오지 못했습니다. 웹 서버로 열었는지 확인해 주세요."); });
  }

  function showModelError(msg) {
    var el = document.getElementById("modelError");
    if (!el) return;
    el.textContent = msg || "";
    el.hidden = !msg;
  }

  /** 모델을 읽어 3D로 보여 준다. 면적은 '자동 분석'을 눌러야 입력칸에 들어간다. */
  function loadModelText(text, label, isDemo) {
    var model;
    try {
      model = window.SEGbxml.parse(text);
    } catch (e) {
      showModelError((e && e.message ? e.message : "gbXML을 읽지 못했습니다.") + " 이전 형상은 그대로 둡니다.");
      return;
    }
    showModelError("");
    if (homeModel && homeModel.solar && homeModel.solar.job) homeModel.solar.job.cancel();
    homeModel = { model: model, label: label, isDemo: isDemo, analyzed: false, solar: null };
    homeRatio.below = 0;
    homeRatio.footprint = NaN;
    recalcRatios();
    updateHomeDerived();
    var empty = document.getElementById("modelEmpty");
    if (empty) empty.hidden = true;
    var badge = document.getElementById("modelBadge");
    if (badge) {
      badge.hidden = false;
      badge.textContent = isDemo ? "데모" : "불러온 파일";
      badge.classList.toggle("is-sample", !!isDemo);
    }
    var src = document.getElementById("modelSource");
    if (src) src.textContent = label + " · 표면 " + model.surfaceCount.toLocaleString("ko-KR") + "개, 실 " + model.spaceCount.toLocaleString("ko-KR") + "개." + (isDemo ? " 실제 건물이 아닌 데모입니다." : " 파일은 이 브라우저 안에서만 읽고 서버로 보내지 않습니다.");
    var analyzeBtn = document.getElementById("modelAnalyzeBtn");
    if (analyzeBtn) analyzeBtn.hidden = false;
    var summaryBtn = document.getElementById("modelSummaryBtn");
    if (summaryBtn) summaryBtn.hidden = true;
    renderModelStats();
    if (modelViewer) modelViewer.setModel(model);
  }

  function metricRows(list) {
    return list.map(function (r) { return "<div class=\"metric-row\"><dt>" + r[0] + "</dt><dd>" + r[1] + "</dd></div>"; }).join("");
  }

  function renderModelStats() {
    var statsEl = document.getElementById("modelStats");
    var warnEl = document.getElementById("modelWarnings");
    if (!statsEl || !homeModel) return;
    var m = homeModel.model;
    var g = m.gfa;
    var rows = [];
    rows.push(["연면적", Number.isFinite(g.total) ? nowrap(fmtNum(g.total, 1) + " ㎡") : "—"]);
    if (Number.isFinite(g.above) && Number.isFinite(g.below)) rows.push(["└ 지상 / 지하", nowrap(fmtNum(g.above, 1) + " ㎡") + " / " + nowrap(fmtNum(g.below, 1) + " ㎡")]);
    rows.push(["건축면적", m.footprintArea > 0 ? nowrap("≈ " + fmtNum(m.footprintArea, 1) + " ㎡") : "—"]);
    rows.push(["옥상면적(지붕 표면)", m.rooftopArea > 0 ? nowrap(fmtNum(m.rooftopArea, 1) + " ㎡") : "—"]);
    rows.push(["층수 · 높이", nowrap("지상 " + m.floorsAbove + "층") + (m.floorsBelow ? " " + nowrap("지하 " + m.floorsBelow + "층") : "") + " · " + nowrap(fmtNum(m.height, 1) + " m")]);
    statsEl.innerHTML = metricRows(rows);
    var notes = m.warnings.slice();
    notes.push("연면적 출처: " + (g.source || "없음") + ". 지상·지하 구분 기준: " + m.groundSource + ".");
    notes.push("건축면적은 지상부 바닥·지붕을 위에서 내려다본 투영 면적(격자 " + fmtNum(m.footprintCell, 2) + " m 근사)입니다. 지하주차장, 지면 높이 데크, 차양은 넣지 않았습니다.");
    notes.push("대지 경계는 gbXML에 없어 대지면적은 직접 입력합니다. 건폐율·용적률은 법정 산정 기준(발코니·주차장 제외 등)을 반영하지 않은 개략값입니다.");
    if (warnEl) warnEl.innerHTML = notes.map(function (w) { return "<li>" + escapeHtml(w) + "</li>"; }).join("");
  }

  function escapeHtml(t) {
    return String(t).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;" }[c]; });
  }

  /** '자동 분석': 연면적·옥상면적·건축면적을 입력칸에 넣고, 대지면적이 있으면 용적률·건폐율을 계산 */
  function analyzeModel() {
    if (!homeModel) return;
    var m = homeModel.model;
    homeModel.analyzed = true;
    if (!homeModel.solar) startSolarAnalysis();
    var areaEl = document.getElementById("optimizerAreaM2");
    var roofEl = document.getElementById("optimizerRoofAreaM2");
    if (areaEl && Number.isFinite(m.gfa.total) && m.gfa.total > 0) areaEl.value = String(Math.round(m.gfa.total * 100) / 100);
    if (roofEl) roofEl.value = m.rooftopArea > 0 ? String(Math.round(m.rooftopArea * 100) / 100) : "0";
    homeRatio.below = Number.isFinite(m.gfa.below) && m.gfa.below > 0 ? m.gfa.below : 0;
    homeRatio.footprint = m.footprintArea > 0 ? m.footprintArea : NaN;
    /* 대지면적이 비어 있으면 건축면적의 2배로 채운다(슬라이더로 1~10배 조절) */
    var siteFill = document.getElementById("optimizerSiteAreaM2");
    if (siteFill && siteFill.value === "" && Number.isFinite(homeRatio.footprint)) siteFill.value = String(Math.round(homeRatio.footprint * SITE_MUL_DEFAULT));
    recalcRatios();
    updateHomeDerived();
    updateHomeConditionSummary();
    updateHomeStale();

    var analyzeBtn = document.getElementById("modelAnalyzeBtn");
    if (analyzeBtn) analyzeBtn.hidden = true;
    var summaryBtn = document.getElementById("modelSummaryBtn");
    if (summaryBtn) {
      summaryBtn.hidden = false;
      summaryBtn.innerHTML = (m.buildingCount > 1 ? nowrap(m.buildingCount + "개 동") + " · " : "") + nowrap("연면적 " + fmtNum(m.gfa.total, 0) + "㎡") + " · " + nowrap("건축 " + fmtNum(m.footprintArea, 0) + "㎡") + " · " + nowrap(m.floorsAbove + "층") + " <span class=\"model-summary-more\" aria-hidden=\"true\">ⓘ</span>";
      summaryBtn.setAttribute("aria-label", "형상 분석 결과 자세히 보기");
    }
  }

  function updateCalcGeo() {
    var usrtEl = document.getElementById("calcGeoUsrt");
    if (!usrtEl) return;
    var kw = parseFloat(document.getElementById("calcGeoKw").value, 10);
    if (!Number.isFinite(kw) || kw < 0) {
      usrtEl.textContent = "—";
      return;
    }
    var usrt = kw / KW_PER_USRT;
    usrtEl.textContent = usrt.toFixed(2) + " USRT";
  }

  function updateCalcGeoCost() {
    var costEl = document.getElementById("calcGeoCost");
    if (!costEl) return;
    var kw = parseFloat(document.getElementById("calcGeoCostKw").value, 10);
    if (!Number.isFinite(kw) || kw < 0) {
      costEl.textContent = "—";
      return;
    }
    costEl.textContent = formatWon(kw * GEOTHERMAL_WON_PER_KW);
  }

  function updateCalcSolar() {
    var el = document.getElementById("calcSolarKwp");
    if (!el) return;
    var area = parseFloat(document.getElementById("calcSolarAreaM2").value, 10);
    if (!Number.isFinite(area) || area < 0) {
      el.textContent = "—";
      return;
    }
    var kwp = area * 0.1;
    el.textContent = kwp.toFixed(2);
  }

  function updateCalcRoof() {
    var kwEl = document.getElementById("calcRoofKwp");
    if (!kwEl) return;
    var area = parseFloat(document.getElementById("calcRoofAreaM2").value, 10);
    if (!Number.isFinite(area) || area < 0) {
      kwEl.textContent = "—";
      return;
    }
    kwEl.textContent = (area * 0.7 * 0.1).toFixed(2);
  }

  function updateCalcPvCost() {
    var costEl = document.getElementById("calcPvCost");
    if (!costEl) return;
    var kwp = parseFloat(document.getElementById("calcPvCostKwp").value, 10);
    if (!Number.isFinite(kwp) || kwp < 0) {
      costEl.textContent = "—";
      return;
    }
    costEl.textContent = formatWon(kwp * PV_WON_PER_KW);
  }

  var MJ_PER_KWH = 3.6;

  function updateGasWonPerKwh() {
    var el = document.getElementById("gasWonPerKwh");
    if (!el) return;
    var gasMj = parseFloat(inputs.gasWonPerMj, 10);
    if (Number.isFinite(gasMj) && gasMj >= 0) {
      var wonPerKwh = gasMj * MJ_PER_KWH;
      el.textContent = wonPerKwh.toFixed(2) + " 원/kWh";
    } else {
      el.textContent = "— 원/kWh";
    }
  }

  function getTotalGasUseKwh() {
    var area = parseFloat(inputs.areaM2, 10);
    if (!Number.isFinite(area) || area < 0) return null;
    var unitGasPrimary = UNIT_ENERGY_KWH_PER_M2_YR * GAS_SHARE;
    var unitGasFinal = unitGasPrimary / GAS_PRIMARY_FACTOR;
    return unitGasFinal * area;
  }

  function getTotalElectricityUseKwh() {
    var area = parseFloat(inputs.areaM2, 10);
    if (!Number.isFinite(area) || area < 0) return null;
    var unitElecPrimary = UNIT_ENERGY_KWH_PER_M2_YR * ELECTRICITY_SHARE;
    var unitElecFinal = unitElecPrimary / ELECTRICITY_PRIMARY_FACTOR;
    return unitElecFinal * area;
  }

  function updateGasAndElectricityUsage() {
    var gasEl = document.getElementById("totalGasUseKwh");
    var gasMjEl = document.getElementById("totalGasUseMj");
    var elecEl = document.getElementById("totalElectricityUseKwh");
    var gas = getTotalGasUseKwh();
    var elec = getTotalElectricityUseKwh();
    if (gasEl) {
      gasEl.textContent = (gas != null && Number.isFinite(gas))
        ? Math.round(gas).toLocaleString("ko-KR") + " kWh/yr"
        : "—";
    }
    if (gasMjEl) {
      if (gas != null && Number.isFinite(gas)) {
        var mj = gas * MJ_PER_KWH;
        gasMjEl.textContent = "(" + Math.round(mj).toLocaleString("ko-KR") + " MJ/yr)";
      } else {
        gasMjEl.textContent = "";
      }
    }
    if (elecEl) {
      elecEl.textContent = (elec != null && Number.isFinite(elec))
        ? Math.round(elec).toLocaleString("ko-KR") + " kWh/yr"
        : "—";
    }
  }

  function updateEnergyCosts() {
    var elecSaveEl = document.getElementById("electricityCostSave");
    var gasSaveEl = document.getElementById("gasCostSave");
    var totalSaveEl = document.getElementById("totalEnergyCostSave");
    var elecKwh = getTotalElectricityUseKwh();
    var gasKwh = getTotalGasUseKwh();
    var smp = parseFloat(inputs.smpWonPerKwh, 10);
    var gasWonPerMj = parseFloat(inputs.gasWonPerMj, 10);
    var gasWonPerKwh = Number.isFinite(gasWonPerMj) ? gasWonPerMj * MJ_PER_KWH : NaN;

    var elecSave = null;
    var gasSave = null;

    /* COP 기준 세이브: 난방·급탕 가스 → 지열 히트펌프(COP 4) 대체, 냉방 전력 → 지열 히트펌프(COP 4) 대체 */
    if (gasKwh != null && Number.isFinite(gasKwh) && gasKwh >= 0 && Number.isFinite(gasWonPerKwh) && gasWonPerKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var heatFromGas = gasKwh * BOILER_EFF;
      var heatPumpElecForHeat = heatFromGas / HEAT_PUMP_COP_HEAT;
      var gasCostCurrent = gasKwh * gasWonPerKwh;
      var elecCostForHeat = heatPumpElecForHeat * smp;
      gasSave = gasCostCurrent - elecCostForHeat;
    }
    if (elecKwh != null && Number.isFinite(elecKwh) && elecKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var elecCool = elecKwh * COOLING_SHARE_OF_ELECTRICITY;
      var coolingLoad = elecCool * AC_COP;
      var geoCoolElec = coolingLoad / HEAT_PUMP_COP_COOL;
      var coolCostCurrent = elecCool * smp;
      var coolCostWithGeo = geoCoolElec * smp;
      elecSave = coolCostCurrent - coolCostWithGeo;
    }

    /* 절감은 지열세대에만 해당: 지열세대/총세대 비율 적용 */
    var ratio = getGeothermalHouseholdRatio();
    if (ratio != null && Number.isFinite(ratio)) {
      if (gasSave != null && Number.isFinite(gasSave)) gasSave = gasSave * ratio;
      if (elecSave != null && Number.isFinite(elecSave)) elecSave = elecSave * ratio;
    } else {
      gasSave = null;
      elecSave = null;
    }

    /* PV·BAPV·BIPV 1차에너지생산량 ÷ 2.75를 전력요금 절감에 가산 */
    var pvPrimary = calcPvPrimaryEnergyProduction();
    if (pvPrimary != null && Number.isFinite(pvPrimary) && pvPrimary >= 0 && Number.isFinite(smp) && smp >= 0) {
      var pvSaveWon = (pvPrimary / ELECTRICITY_PRIMARY_FACTOR) * smp;
      elecSave = (elecSave != null && Number.isFinite(elecSave) ? elecSave : 0) + pvSaveWon;
    }

    if (gasSaveEl) {
      gasSaveEl.textContent = (gasSave != null && Number.isFinite(gasSave)) ? formatWon(gasSave) + "/yr" : "—";
    }
    if (elecSaveEl) {
      elecSaveEl.textContent = (elecSave != null && Number.isFinite(elecSave)) ? formatWon(elecSave) + "/yr" : "—";
    }
    if (totalSaveEl) {
      var totalSave = (elecSave != null && Number.isFinite(elecSave) ? elecSave : 0) + (gasSave != null && Number.isFinite(gasSave) ? gasSave : 0);
      if (totalSave > 0 || (elecSave != null && Number.isFinite(elecSave)) || (gasSave != null && Number.isFinite(gasSave))) {
        totalSaveEl.textContent = formatWon(totalSave) + "/yr";
        updatePaybackPeriod(totalSave);
      } else {
        totalSaveEl.textContent = "—";
        updatePaybackPeriod(null);
      }
    } else {
      updatePaybackPeriod(getTotalEnergyCostSaveAmount());
    }
    updateNpvIrrReport();
  }

  function getTotalEnergyCostSaveAmount() {
    var elecKwh = getTotalElectricityUseKwh();
    var gasKwh = getTotalGasUseKwh();
    var smp = parseFloat(inputs.smpWonPerKwh, 10);
    var gasWonPerMj = parseFloat(inputs.gasWonPerMj, 10);
    var gasWonPerKwh = Number.isFinite(gasWonPerMj) ? gasWonPerMj * MJ_PER_KWH : NaN;
    var elecSave = null;
    var gasSave = null;
    if (gasKwh != null && Number.isFinite(gasKwh) && gasKwh >= 0 && Number.isFinite(gasWonPerKwh) && gasWonPerKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var heatFromGas = gasKwh * BOILER_EFF;
      var heatPumpElecForHeat = heatFromGas / HEAT_PUMP_COP_HEAT;
      var gasCostCurrent = gasKwh * gasWonPerKwh;
      var elecCostForHeat = heatPumpElecForHeat * smp;
      gasSave = gasCostCurrent - elecCostForHeat;
    }
    if (elecKwh != null && Number.isFinite(elecKwh) && elecKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var elecCool = elecKwh * COOLING_SHARE_OF_ELECTRICITY;
      var coolingLoad = elecCool * AC_COP;
      var geoCoolElec = coolingLoad / HEAT_PUMP_COP_COOL;
      var coolCostCurrent = elecCool * smp;
      var coolCostWithGeo = geoCoolElec * smp;
      elecSave = coolCostCurrent - coolCostWithGeo;
    }
    var ratio = getGeothermalHouseholdRatio();
    if (ratio != null && Number.isFinite(ratio)) {
      if (gasSave != null && Number.isFinite(gasSave)) gasSave = gasSave * ratio;
      if (elecSave != null && Number.isFinite(elecSave)) elecSave = elecSave * ratio;
    } else {
      gasSave = null;
      elecSave = null;
    }
    /* PV·BAPV·BIPV 1차에너지생산량 ÷ 2.75를 전력요금 절감에 가산 */
    var pvPrimary = calcPvPrimaryEnergyProduction();
    if (pvPrimary != null && Number.isFinite(pvPrimary) && pvPrimary >= 0 && Number.isFinite(smp) && smp >= 0) {
      var pvSaveWon = (pvPrimary / ELECTRICITY_PRIMARY_FACTOR) * smp;
      elecSave = (elecSave != null && Number.isFinite(elecSave) ? elecSave : 0) + pvSaveWon;
    }
    if (elecSave != null && Number.isFinite(elecSave) && gasSave != null && Number.isFinite(gasSave)) {
      return elecSave + gasSave;
    }
    /* PV만 있거나 한쪽만 있는 경우 */
    var total = (elecSave != null && Number.isFinite(elecSave) ? elecSave : 0) + (gasSave != null && Number.isFinite(gasSave) ? gasSave : 0);
    return total;
  }

  /** 전력/가스 절감 분리. overrides: { smp, gasWonPerMj } (미지정 시 inputs 사용). 민감도 분석용 */
  function getEnergySaves(overrides) {
    var o = overrides || {};
    var smp = o.smp != null && Number.isFinite(o.smp) ? o.smp : parseFloat(inputs.smpWonPerKwh, 10);
    var gasWonPerMj = o.gasWonPerMj != null && Number.isFinite(o.gasWonPerMj) ? o.gasWonPerMj : parseFloat(inputs.gasWonPerMj, 10);
    var gasWonPerKwh = Number.isFinite(gasWonPerMj) ? gasWonPerMj * MJ_PER_KWH : NaN;
    var elecKwh = getTotalElectricityUseKwh();
    var gasKwh = getTotalGasUseKwh();
    var elecSave = null;
    var gasSave = null;
    if (gasKwh != null && Number.isFinite(gasKwh) && gasKwh >= 0 && Number.isFinite(gasWonPerKwh) && gasWonPerKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var heatFromGas = gasKwh * BOILER_EFF;
      var heatPumpElecForHeat = heatFromGas / HEAT_PUMP_COP_HEAT;
      var gasCostCurrent = gasKwh * gasWonPerKwh;
      var elecCostForHeat = heatPumpElecForHeat * smp;
      gasSave = gasCostCurrent - elecCostForHeat;
    }
    if (elecKwh != null && Number.isFinite(elecKwh) && elecKwh >= 0 && Number.isFinite(smp) && smp >= 0) {
      var elecCool = elecKwh * COOLING_SHARE_OF_ELECTRICITY;
      var coolingLoad = elecCool * AC_COP;
      var geoCoolElec = coolingLoad / HEAT_PUMP_COP_COOL;
      var coolCostCurrent = elecCool * smp;
      var coolCostWithGeo = geoCoolElec * smp;
      elecSave = coolCostCurrent - coolCostWithGeo;
    }
    var ratio = getGeothermalHouseholdRatio();
    if (ratio != null && Number.isFinite(ratio)) {
      if (gasSave != null && Number.isFinite(gasSave)) gasSave = gasSave * ratio;
      if (elecSave != null && Number.isFinite(elecSave)) elecSave = elecSave * ratio;
    } else {
      gasSave = null;
      elecSave = null;
    }
    var pvPrimary = calcPvPrimaryEnergyProduction();
    if (pvPrimary != null && Number.isFinite(pvPrimary) && pvPrimary >= 0 && Number.isFinite(smp) && smp >= 0) {
      var pvSaveWon = (pvPrimary / ELECTRICITY_PRIMARY_FACTOR) * smp;
      elecSave = (elecSave != null && Number.isFinite(elecSave) ? elecSave : 0) + pvSaveWon;
    }
    var es = elecSave != null && Number.isFinite(elecSave) ? elecSave : 0;
    var gs = gasSave != null && Number.isFinite(gasSave) ? gasSave : 0;
    return { electricitySave: es, gasSave: gs, totalSave: es + gs };
  }

  function updatePaybackPeriod(annualSave) {
    var el = document.getElementById("paybackPeriod");
    if (!el) return;
    var save = annualSave != null ? annualSave : getTotalEnergyCostSaveAmount();
    var investment = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var taxSave = getAcquisitionTaxSaveAmount();
    if (taxSave == null) taxSave = 0;
    var netInvestment = (investment != null && Number.isFinite(investment)) ? investment - taxSave : null;
    if (netInvestment != null && netInvestment >= 0 && save != null && Number.isFinite(save) && save > 0) {
      var years = netInvestment / save;
      el.textContent = (years % 1 === 0 ? Math.round(years) : years.toFixed(1)) + "년";
    } else {
      el.textContent = "—";
    }
  }

  var UNIT_ENERGY_KWH_PER_M2_YR = 120;
  var GAS_SHARE = 0.625;
  var ELECTRICITY_SHARE = 0.375;
  var GAS_PRIMARY_FACTOR = 1.1;
  /** 지역난방 1차에너지 환산계수 (가스 1.1 대비 비공급 구역 단위소요량 산정용) */
  var DISTRICT_HEATING_PRIMARY_FACTOR = 0.728;
  var ELECTRICITY_PRIMARY_FACTOR = 2.75;
  var BOILER_EFF = 0.9;
  var HEAT_PUMP_COP_HEAT = 4;
  var AC_COP = 2.5;
  var HEAT_PUMP_COP_COOL = 4;
  var COOLING_SHARE_OF_ELECTRICITY = 0.5;
  var PV_WON_PER_KW = 2068 * 1000;
  var BAPV_WON_PER_KW = PV_WON_PER_KW * 2;
  var BIPV_WON_PER_KW = PV_WON_PER_KW * 3;
  var GEOTHERMAL_WON_PER_KW = 1394 * 1000;
  var KW_PER_USRT = 3.517;
  var PIPE_WON_PER_M = {
    "100A": 3829293,
    "150A": 4455534,
    "200A": 4473246,
    "250A": 4456991,
    "300A": 4799793,
    "350A": 5054100,
    "400A": 5320712
  };

  function formatWon(n) {
    if (!Number.isFinite(n)) return "—";
    if (n < 0) return "-" + Math.round(-n).toLocaleString("ko-KR") + "원";
    return Math.round(n).toLocaleString("ko-KR") + "원";
  }

  function getHelpText(key) {
    if (!key) return "";
    if (HELP_MEMOS[key]) return HELP_MEMOS[key];
    if (key === "geothermalCapacityKw") return "지열 kW당 단가: " + formatWon(GEOTHERMAL_WON_PER_KW);
    if (key === "solarPvKwp") return "PV kWp당 단가: " + formatWon(PV_WON_PER_KW);
    if (key === "solarBapvKwp") return "BAPV kWp당 단가: " + formatWon(BAPV_WON_PER_KW);
    if (key === "solarBipvKwp") return "BIPV kWp당 단가: " + formatWon(BIPV_WON_PER_KW);
    var pipeMatch = key && key.match(/^pipeLength(100A|150A|200A|250A|300A|350A|400A)$/);
    if (pipeMatch && PIPE_WON_PER_M[pipeMatch[1]]) {
      return pipeMatch[1] + " 열수송관 m당 단가: " + formatWon(PIPE_WON_PER_M[pipeMatch[1]]);
    }
    return "";
  }

  function updateAllCosts() {
    var g = parseFloat(inputs.geothermalCapacityKw, 10) || 0;
    var pv = parseFloat(inputs.solarPvKwp, 10) || 0;
    var bapv = parseFloat(inputs.solarBapvKwp, 10) || 0;
    var bipv = parseFloat(inputs.solarBipvKwp, 10) || 0;
    var geoCost = g * GEOTHERMAL_WON_PER_KW;
    var usrt = g / KW_PER_USRT;
    if (Number.isFinite(g) && g > 0 && Number.isFinite(usrt)) {
      setCost("costGeothermal", geoCost, formatWon(geoCost) + " (" + usrt.toFixed(1) + " USRT)");
    } else {
      setCost("costGeothermal", null, "—");
    }
    setCost("costPv", pv * PV_WON_PER_KW);
    setCost("costBapv", bapv * BAPV_WON_PER_KW);
    setCost("costBipv", bipv * BIPV_WON_PER_KW);
    setCost("costPipe100A", (parseFloat(inputs.pipeLength100A, 10) || 0) * PIPE_WON_PER_M["100A"]);
    setCost("costPipe150A", (parseFloat(inputs.pipeLength150A, 10) || 0) * PIPE_WON_PER_M["150A"]);
    setCost("costPipe200A", (parseFloat(inputs.pipeLength200A, 10) || 0) * PIPE_WON_PER_M["200A"]);
    setCost("costPipe250A", (parseFloat(inputs.pipeLength250A, 10) || 0) * PIPE_WON_PER_M["250A"]);
    setCost("costPipe300A", (parseFloat(inputs.pipeLength300A, 10) || 0) * PIPE_WON_PER_M["300A"]);
    setCost("costPipe350A", (parseFloat(inputs.pipeLength350A, 10) || 0) * PIPE_WON_PER_M["350A"]);
    setCost("costPipe400A", (parseFloat(inputs.pipeLength400A, 10) || 0) * PIPE_WON_PER_M["400A"]);
    updateTotalEnergyFacilityCost();
    updateCostAfterAcquisitionTaxSave();
  }

  function getTotalEnergyFacilityCost(geothermalHalf, forEconomics) {
    var g = parseFloat(inputs.geothermalCapacityKw, 10) || 0;
    var pv = parseFloat(inputs.solarPvKwp, 10) || 0;
    var bapv = parseFloat(inputs.solarBapvKwp, 10) || 0;
    var bipv = parseFloat(inputs.solarBipvKwp, 10) || 0;
    var geoCost = g * GEOTHERMAL_WON_PER_KW;
    if (forEconomics) geoCost = geoCost * 0.75; /* 지열 시 보일러/에어컨 미설치 효과: 대체 설비 가격 1/4 가정 */
    if (geothermalHalf) geoCost = geoCost * 0.5;
    var pvCost = pv * PV_WON_PER_KW + bapv * BAPV_WON_PER_KW + bipv * BIPV_WON_PER_KW;
    var pipeCost = 0;
    ["100A", "150A", "200A", "250A", "300A", "350A", "400A"].forEach(function (key) {
      var len = parseFloat(inputs["pipeLength" + key], 10) || 0;
      pipeCost += len * PIPE_WON_PER_M[key];
    });
    return geoCost + pvCost + pipeCost;
  }

  function updateTotalEnergyFacilityCost() {
    var totalFull = getTotalEnergyFacilityCost(false, false);
    var totalTab2 = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var textFull = (Number.isFinite(totalFull) && totalFull >= 0) ? formatWon(totalFull) : "—";
    var textTab2 = (Number.isFinite(totalTab2) && totalTab2 >= 0) ? formatWon(totalTab2) : "—";
    var el = document.getElementById("totalEnergyFacilityCost");
    if (el) el.textContent = textFull;
    var el2 = document.getElementById("totalEnergyFacilityCostTab2");
    if (el2) el2.textContent = textTab2;
    updatePaybackPeriod();
    updateNpvIrrReport();
  }

  function getAcquisitionTaxSaveAmount() {
    var cost = getConstructionCost();
    var rate = getSelfSufficiencyRate();
    var grade = getGradeFromSelfSufficiency(rate);
    if (cost == null || !Number.isFinite(cost) || grade == null) return null;
    var discount = TAX_DISCOUNT_BY_GRADE[grade];
    return cost * TAX_RATE_BASE * discount;
  }

  function updateCostAfterAcquisitionTaxSave() {
    var el = document.getElementById("costAfterAcquisitionTaxSave");
    if (!el) return;
    var total = getTotalEnergyFacilityCost(false, false);
    var save = getAcquisitionTaxSaveAmount();
    if (save == null) save = 0;
    if (Number.isFinite(total) && total >= 0 && Number.isFinite(save)) {
      var after = Math.max(0, total - save);
      el.textContent = formatWon(after);
    } else {
      el.textContent = "—";
    }
  }

  function setCost(id, value, displayText) {
    var el = document.getElementById(id);
    if (!el) return;
    if (displayText !== undefined) {
      el.textContent = displayText;
      return;
    }
    el.textContent = formatWon(value);
  }

  function calcPrimaryEnergyProduction() {
    var pv = parseFloat(inputs.solarPvKwp, 10) || 0;
    var bapv = parseFloat(inputs.solarBapvKwp, 10) || 0;
    var bipv = parseFloat(inputs.solarBipvKwp, 10) || 0;
    var geo = parseFloat(inputs.geothermalCapacityKw, 10) || 0;
    if (!Number.isFinite(pv)) pv = 0;
    if (!Number.isFinite(bapv)) bapv = 0;
    if (!Number.isFinite(bipv)) bipv = 0;
    if (!Number.isFinite(geo)) geo = 0;
    var kwhPerYr = geo * 638 + pv * 2000 + bapv * 1111 + bipv * 1111;
    if (kwhPerYr === 0) return null;
    return kwhPerYr;
  }

  /** PV·BAPV·BIPV만의 1차에너지생산량(kWh/yr). 전력요금 절감 가산용 */
  function calcPvPrimaryEnergyProduction() {
    var pv = parseFloat(inputs.solarPvKwp, 10) || 0;
    var bapv = parseFloat(inputs.solarBapvKwp, 10) || 0;
    var bipv = parseFloat(inputs.solarBipvKwp, 10) || 0;
    if (!Number.isFinite(pv)) pv = 0;
    if (!Number.isFinite(bapv)) bapv = 0;
    if (!Number.isFinite(bipv)) bipv = 0;
    return pv * 2000 + bapv * 1111 + bipv * 1111;
  }

  function updatePrimaryEnergyProduction() {
    var el = document.getElementById("primaryEnergyProduction");
    if (!el) return;
    var v = calcPrimaryEnergyProduction();
    if (v !== null && Number.isFinite(v)) {
      el.textContent = Math.round(v).toLocaleString("ko-KR") + " kWh/yr";
    } else {
      el.textContent = "—";
    }
  }

  function getPrimaryEnergyRequired() {
    var area = parseFloat(inputs.areaM2, 10);
    if (!Number.isFinite(area) || area < 0) return null;
    /* 지역난방 미선택 시에는 전 연면적에 120 적용 */
    if (!inputs.checkDistrictHeating) return area * UNIT_ENERGY_KWH_PER_M2_YR;
    var c = getGeothermalAndNonSupplyCounts();
    var safety = parseFloat(inputs.primaryEnergySafetyFactor, 10);
    if (!Number.isFinite(safety) || safety <= 0) safety = 1;
    /* 비공급 구역(지역난방): 120×0.375 + 120×0.625×(0.728/1.1)×안전율 */
    var unitDistrictHeating = UNIT_ENERGY_KWH_PER_M2_YR * ELECTRICITY_SHARE + UNIT_ENERGY_KWH_PER_M2_YR * GAS_SHARE * (DISTRICT_HEATING_PRIMARY_FACTOR / GAS_PRIMARY_FACTOR) * safety;
    if (c.total > 0 && (c.geoHouseholds > 0 || c.nonGeo > 0)) {
      var geoArea = area * (c.geoHouseholds / c.total);
      var nonSupplyArea = area * (c.nonGeo / c.total);
      return geoArea * UNIT_ENERGY_KWH_PER_M2_YR + nonSupplyArea * unitDistrictHeating;
    }
    return area * UNIT_ENERGY_KWH_PER_M2_YR;
  }

  function updatePrimaryEnergyRequired() {
    var el = document.getElementById("primaryEnergyRequired");
    if (!el) return;
    var v = getPrimaryEnergyRequired();
    if (v !== null && Number.isFinite(v)) {
      el.textContent = Math.round(v).toLocaleString("ko-KR") + " kWh/yr";
    } else {
      el.textContent = "—";
    }
  }

  var USRT_PER_HOUSEHOLD_REF = 3;
  var REF_AREA_M2_PER_HOUSEHOLD = 85;

  function updateGeothermalHouseholds() {
    var geoEl = document.getElementById("geothermalHouseholds");
    var nonEl = document.getElementById("nonGeothermalHouseholds");
    var districtEl = document.getElementById("districtHeatingHouseholds");
    if (!geoEl || !nonEl) return;
    var c = getGeothermalAndNonSupplyCounts();
    var geoKw = parseFloat(inputs.geothermalCapacityKw, 10) || 0;
    var avgArea = parseFloat(inputs.avgDedicatedAreaM2, 10);
    var hasGeo = Number.isFinite(geoKw) && geoKw > 0 && Number.isFinite(avgArea) && avgArea > 0;
    var districtHeating = !!inputs.checkDistrictHeating;
    var hasCount = c.total > 0 || c.geoHouseholds > 0;

    geoEl.textContent = "지열세대: " + (hasGeo ? c.geoHouseholds : "—");
    if (districtEl) {
      districtEl.style.display = "";
      districtEl.textContent = "지역난방세대: " + (districtHeating && hasCount ? c.nonGeo : (hasCount ? 0 : "—"));
    }
    nonEl.textContent = "개별난방세대: " + (!districtHeating && hasCount ? c.nonGeo : (hasCount ? 0 : "—"));
  }

  /** 지열 공급 세대수·비공급 세대수·총 세대수. 비공급 = 지역난방 적용 구역. */
  function getGeothermalAndNonSupplyCounts() {
    var geoKw = parseFloat(inputs.geothermalCapacityKw, 10) || 0;
    var avgArea = parseFloat(inputs.avgDedicatedAreaM2, 10);
    var totalHouseholds = parseFloat(inputs.householdCount, 10) || 0;
    var total = Number.isFinite(totalHouseholds) && totalHouseholds >= 0 ? Math.floor(totalHouseholds) : 0;
    var geoHouseholds = 0;
    if (total > 0 && Number.isFinite(geoKw) && geoKw > 0 && Number.isFinite(avgArea) && avgArea > 0) {
      var geoUSRT = geoKw / KW_PER_USRT;
      geoHouseholds = Math.floor(geoUSRT * REF_AREA_M2_PER_HOUSEHOLD / (USRT_PER_HOUSEHOLD_REF * avgArea));
      if (!Number.isFinite(geoHouseholds) || geoHouseholds < 0) geoHouseholds = 0;
    }
    var nonGeo = Math.max(0, total - geoHouseholds);
    return { geoHouseholds: geoHouseholds, nonGeo: nonGeo, total: total };
  }

  /** 지열세대/총세대 비율. 절감요금에 곱할 때 사용. 총세대 0이면 null. */
  function getGeothermalHouseholdRatio() {
    var c = getGeothermalAndNonSupplyCounts();
    if (c.total <= 0) return null;
    return c.geoHouseholds / c.total;
  }

  var M2_PER_PYEONG = 3.3058;

  function updateAreaPyeong() {
    var el = document.getElementById("areaPyeong");
    if (!el) return;
    var v = parseFloat(inputs.areaM2, 10);
    if (Number.isFinite(v) && v >= 0) {
      el.textContent = (v / M2_PER_PYEONG).toFixed(1) + " 평";
    } else {
      el.textContent = "— 평";
    }
  }

  function getConstructionCost() {
    var area = parseFloat(inputs.areaM2, 10);
    if (!Number.isFinite(area) || area < 0) return null;
    return area * COST_PER_M2;
  }

  function updateConstructionCost() {
    var el = document.getElementById("constructionCost");
    if (!el) return;
    var v = getConstructionCost();
    if (v !== null && Number.isFinite(v)) {
      el.textContent = "공사비: " + formatWon(v);
    } else {
      el.textContent = "공사비: —";
    }
  }

  function getSelfSufficiencyRate() {
    var prod = calcPrimaryEnergyProduction();
    var req = getPrimaryEnergyRequired();
    if (prod == null || req == null || !Number.isFinite(prod) || !Number.isFinite(req) || req <= 0) return null;
    return (prod / req) * 100;
  }

  function getGradeFromSelfSufficiency(rate) {
    if (rate == null || !Number.isFinite(rate)) return null;
    if (rate >= 100) return 1;
    if (rate >= 80) return 2;
    if (rate >= 60) return 3;
    if (rate >= 40) return 4;
    if (rate >= 20) return 5;
    return null;
  }

  function updateSelfSufficiencyRate() {
    var el = document.getElementById("selfSufficiencyRate");
    if (!el) return;
    var rate = getSelfSufficiencyRate();
    if (rate !== null && Number.isFinite(rate)) {
      el.textContent = rate.toFixed(1) + "%";
    } else {
      el.textContent = "—";
    }
    updateReportGrade();
  }

  function updateReportGrade() {
    var el = document.getElementById("reportGradeLabel");
    if (!el) return;
    var rate = getSelfSufficiencyRate();
    var grade = getGradeFromSelfSufficiency(rate);
    if (grade !== null) {
      el.textContent = grade + "등급";
    } else {
      el.textContent = "—";
    }
  }

  var TAX_RATE_BASE = 0.0316;
  var TAX_DISCOUNT_BY_GRADE = { 1: 0.20, 2: 0.20, 3: 0.20, 4: 0.18, 5: 0.15 };

  /* NPV/IRR 프로젝션 가정: 자기자본 100%, 할인율 4.5%, 물가상승 2%, 20년, 법인세율 25% */
  var DISCOUNT_RATE = 0.045;
  var INFLATION_RATE = 0.02;
  var PROJECTION_YEARS = 20;
  var CORPORATE_TAX_RATE = 0.25;

  /** 20년 프로젝션: 투자비·취득세절감·에너지절감 기준 세전/세후 이익 및 캐시플로우 */
  function getProjectionData() {
    var investment = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var taxSave = getAcquisitionTaxSaveAmount();
    var annualSave = getTotalEnergyCostSaveAmount();
    if (taxSave == null) taxSave = 0;
    if (investment == null || !Number.isFinite(investment)) investment = 0;
    if (annualSave == null || !Number.isFinite(annualSave)) annualSave = 0;

    var preTax = [];
    var tax = [];
    var afterTax = [];
    var cashFlows = [];

    var cf0 = taxSave - investment;
    cashFlows.push(cf0);
    preTax.push(cf0);
    tax.push(cf0 >= 0 ? cf0 * CORPORATE_TAX_RATE : 0);
    afterTax.push(cf0 - (cf0 >= 0 ? cf0 * CORPORATE_TAX_RATE : 0));

    for (var t = 1; t <= PROJECTION_YEARS; t++) {
      var energySaveT = annualSave * Math.pow(1 + INFLATION_RATE, t - 1);
      preTax.push(energySaveT);
      var taxT = energySaveT >= 0 ? energySaveT * CORPORATE_TAX_RATE : 0;
      tax.push(taxT);
      afterTax.push(energySaveT - taxT);
      cashFlows.push(energySaveT - taxT);
    }

    return {
      investment: investment,
      taxSave: taxSave,
      annualSave: annualSave,
      preTax: preTax,
      tax: tax,
      afterTax: afterTax,
      cashFlows: cashFlows
    };
  }

  /** 민감도 분석용: 투자비·취득세절감·연간절감을 직접 넣어 프로젝션 데이터 생성 */
  function getProjectionDataFromParams(investment, taxSave, annualSave) {
    if (investment == null || !Number.isFinite(investment)) investment = 0;
    if (taxSave == null || !Number.isFinite(taxSave)) taxSave = 0;
    if (annualSave == null || !Number.isFinite(annualSave)) annualSave = 0;
    var preTax = [];
    var tax = [];
    var afterTax = [];
    var cashFlows = [];
    var cf0 = taxSave - investment;
    cashFlows.push(cf0);
    preTax.push(cf0);
    tax.push(cf0 >= 0 ? cf0 * CORPORATE_TAX_RATE : 0);
    afterTax.push(cf0 - (cf0 >= 0 ? cf0 * CORPORATE_TAX_RATE : 0));
    for (var t = 1; t <= PROJECTION_YEARS; t++) {
      var energySaveT = annualSave * Math.pow(1 + INFLATION_RATE, t - 1);
      preTax.push(energySaveT);
      var taxT = energySaveT >= 0 ? energySaveT * CORPORATE_TAX_RATE : 0;
      tax.push(taxT);
      afterTax.push(energySaveT - taxT);
      cashFlows.push(energySaveT - taxT);
    }
    return {
      investment: investment,
      taxSave: taxSave,
      annualSave: annualSave,
      preTax: preTax,
      tax: tax,
      afterTax: afterTax,
      cashFlows: cashFlows
    };
  }

  function calcNPV(cashFlows, discountRate) {
    var npv = 0;
    for (var t = 0; t < cashFlows.length; t++) {
      npv += cashFlows[t] / Math.pow(1 + discountRate, t);
    }
    return npv;
  }

  function calcIRR(cashFlows) {
    var r = 0.05;
    for (var iter = 0; iter < 100; iter++) {
      var npv = calcNPV(cashFlows, r);
      var dnpv = 0;
      for (var t = 0; t < cashFlows.length; t++) {
        dnpv -= t * cashFlows[t] / Math.pow(1 + r, t + 1);
      }
      if (Math.abs(dnpv) < 1e-10) break;
      var rNew = r - npv / dnpv;
      if (rNew < -0.5) rNew = -0.5;
      if (rNew > 2) rNew = 2;
      if (Math.abs(rNew - r) < 1e-8) break;
      r = rNew;
    }
    return r;
  }

  /** 최적화용: 주어진 지열·PV 용량으로 시나리오 지표 계산 (inputs 일시 변경 후 복원).
   *  optRequired: 최적화 시 사용한 1차에너지 소요량(kWh). 넘기면 자립률을 production/optRequired*100으로 계산(지역난방 시 분모 일치). */
  function getScenarioMetrics(geoKw, pvKwp, bapvKwp, bipvKwp, optRequired) {
    if (bapvKwp == null || !Number.isFinite(bapvKwp)) bapvKwp = 0;
    if (bipvKwp == null || !Number.isFinite(bipvKwp)) bipvKwp = 0;
    var savedGeo = inputs.geothermalCapacityKw;
    var savedPv = inputs.solarPvKwp;
    var savedBapv = inputs.solarBapvKwp;
    var savedBipv = inputs.solarBipvKwp;
    inputs.geothermalCapacityKw = geoKw;
    inputs.solarPvKwp = pvKwp;
    inputs.solarBapvKwp = bapvKwp;
    inputs.solarBipvKwp = bipvKwp;
    var investment = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    if (investment == null || !Number.isFinite(investment)) investment = 0;
    var taxSave = getAcquisitionTaxSaveAmount();
    if (taxSave == null || !Number.isFinite(taxSave)) taxSave = 0;
    var annualSave = getTotalEnergyCostSaveAmount();
    if (annualSave == null || !Number.isFinite(annualSave)) annualSave = 0;
    var prod = calcPrimaryEnergyProduction();
    var rate = getSelfSufficiencyRate();
    if (optRequired != null && Number.isFinite(optRequired) && optRequired > 0 && prod != null && Number.isFinite(prod)) {
      rate = (prod / optRequired) * 100;
    }
    var proj = getProjectionDataFromParams(investment, taxSave, annualSave);
    var npv = calcNPV(proj.cashFlows, DISCOUNT_RATE);
    var irr = calcIRR(proj.cashFlows);
    inputs.geothermalCapacityKw = savedGeo;
    inputs.solarPvKwp = savedPv;
    inputs.solarBapvKwp = savedBapv;
    inputs.solarBipvKwp = savedBipv;
    return {
      investment: investment,
      taxSave: taxSave,
      annualSave: annualSave,
      selfSufficiencyRate: rate,
      npv: npv,
      irr: irr
    };
  }

  /** 옥상 최대 PV: 간이계산기와 동일 (옥상면적 × 70% × 100 W) → kWp */
  function getMaxPvKwpFromRoof(roofAreaM2) {
    if (!Number.isFinite(roofAreaM2) || roofAreaM2 <= 0) return 0;
    return roofAreaM2 * 0.7 * 0.1;
  }

  /** 부지 최대 지열: 정사각형 부지, 간격 7m, 1기당 3 USRT */
  function getMaxGeoKwFromSite(siteAreaM2) {
    if (!Number.isFinite(siteAreaM2) || siteAreaM2 <= 0) return 0;
    var side = Math.sqrt(siteAreaM2);
    var boreholesPerSide = Math.floor(side / 7) + 1;
    var totalBoreholes = boreholesPerSide * boreholesPerSide;
    var maxUSRT = totalBoreholes * 3;
    return maxUSRT * KW_PER_USRT;
  }

  /** 자립률 목표에 맞춰 지열·PV·BAPV·BIPV 채우기 (옥상/부지 제한 반영).
   *  기존 runOptimizer의 추천 알고리즘을 그대로 옮긴 것으로, 계산 순서·상수·반복 조건은 바꾸지 않았다.
   *  달라진 점: 입력을 DOM 대신 cond로 받고, inputs는 계산 뒤 원래 값으로 되돌린다. */
  function findRecommendation(cond) {
    var targetVal = cond.target;
    if (!Number.isFinite(targetVal) || targetVal < 0 || targetVal > 100) {
      return { error: "목표 자립률을 0~100 사이 숫자로 입력해 주세요.", field: "optimizerTargetSelfSufficiency" };
    }
    /* 히스테리시스: 사용자가 입력한 자립률보다 0.1% 높은 값을 내부 목표로 사용 */
    var internalTargetVal = targetVal + 0.1;
    var areaVal = cond.area;
    if (!Number.isFinite(areaVal) || areaVal <= 0) {
      return { error: "연면적을 입력해 주세요.", field: "optimizerAreaM2" };
    }
    var roofVal = cond.roof;
    var siteVal = cond.site;

    return withScenarioInputs(cond, null, function () {
      var required = getPrimaryEnergyRequired();
      if (required == null || !Number.isFinite(required) || required <= 0) {
        return { error: "연면적을 확인해 주세요.", field: "optimizerAreaM2" };
      }
      var maxPv = getMaxPvKwpFromRoof(roofVal);
      var maxGeo = getMaxGeoKwFromSite(siteVal);
      var mode = inputs.optimizerMode;
      var districtHeating = !!inputs.checkDistrictHeating;

      var geo = 0;
      var pv = 0;
      var bapv = 0;
      var bipv = 0;
      var maxIter = 20;
      var iter = 0;

      /* 지역난방 선택 시: 지열 설치량에 따라 1차에너지 소요량(required)이 바뀌므로,
         목표 자립률을 만족할 때까지 required 갱신하며 반복 계산 */
      for (;;) {
        inputs.geothermalCapacityKw = geo;
        required = getPrimaryEnergyRequired();
        if (required == null || !Number.isFinite(required) || required <= 0) break;
        var targetProduction = (internalTargetVal / 100) * required;
        var remaining = targetProduction;

        if (mode === "investment") {
          pv = Math.min(maxPv, remaining / 2000);
          if (!Number.isFinite(pv) || pv < 0) pv = 0;
          remaining -= pv * 2000;
          geo = Math.min(maxGeo, remaining / 638);
          if (!Number.isFinite(geo) || geo < 0) geo = 0;
          remaining -= geo * 638;
          if (remaining > 0) {
            bapv = remaining / 1111;
            if (!Number.isFinite(bapv) || bapv < 0) bapv = 0;
            remaining -= bapv * 1111;
            if (remaining > 0) bipv = remaining / 1111;
          }
        } else {
          geo = Math.min(maxGeo, remaining / 638);
          if (!Number.isFinite(geo) || geo < 0) geo = 0;
          remaining -= geo * 638;
          pv = Math.min(maxPv, remaining / 2000);
          if (!Number.isFinite(pv) || pv < 0) pv = 0;
          remaining -= pv * 2000;
          if (remaining > 0) {
            bapv = remaining / 1111;
            if (!Number.isFinite(bapv) || bapv < 0) bapv = 0;
            remaining -= bapv * 1111;
            if (remaining > 0) bipv = remaining / 1111;
          }
        }

        var actualProduction = geo * 638 + pv * 2000 + bapv * 1111 + bipv * 1111;
        var shortfall = targetProduction - actualProduction;
        if (shortfall > 1e-6) {
          if (bipv > 0) bipv += shortfall / 1111;
          else if (bapv > 0) bapv += shortfall / 1111;
          else if (geo > 0) geo += shortfall / 638;
          else if (pv > 0) pv += shortfall / 2000;
        }
        actualProduction = geo * 638 + pv * 2000 + bapv * 1111 + bipv * 1111;

        if (!districtHeating) break;
        inputs.geothermalCapacityKw = geo;
        var requiredAfter = getPrimaryEnergyRequired();
        if (requiredAfter == null || !Number.isFinite(requiredAfter) || requiredAfter <= 0) break;
        var rateAfter = (actualProduction / requiredAfter) * 100;
        if (rateAfter >= internalTargetVal - 0.01 || iter >= maxIter - 1) {
          required = requiredAfter;
          break;
        }
        iter++;
      }

      var m = getScenarioMetrics(geo, pv, bapv, bipv, required);
      var rate = m.selfSufficiencyRate;
      if (rate == null || !Number.isFinite(rate) || rate < internalTargetVal - 0.5) {
        return { error: "자립률 " + targetVal + "%를 만족하는 조합을 찾지 못했습니다. 옥상면적·대지면적을 늘리거나 목표를 낮춰 주세요." };
      }
      return {
        geo: geo,
        pv: pv,
        bapv: bapv,
        bipv: bipv,
        rate: rate,
        metrics: m,
        required: required,
        maxPv: maxPv,
        maxGeo: maxGeo
      };
    });
  }

  function showHomeError(msg, fieldId) {
    var el = document.getElementById("homeError");
    if (!el) return;
    if (!msg) {
      el.hidden = true;
      el.textContent = "";
      return;
    }
    el.textContent = msg;
    el.hidden = false;
    if (fieldId) {
      var f = document.getElementById(fieldId);
      if (f) {
        var details = f.closest("details");
        if (details) details.open = true;
        f.focus();
      }
    }
  }

  /** '추천 조합 보기' */
  function runOptimizer() {
    var resultEl = document.getElementById("optimizerResult");
    var cond = getHomeConditions();
    var rec = findRecommendation(cond);
    if (rec.error) {
      homeRec = null;
      homePreview = null;
      if (resultEl) resultEl.innerHTML = "";
      if (planViewer) { planViewer.destroy(); planViewer = null; }
      showHomeStep("input");
      showHomeError(rec.error, rec.field);
      return;
    }
    showHomeError("");
    homeRec = {
      cond: cond,
      rec: { geo: rec.geo, pv: rec.pv, bapv: rec.bapv, bipv: rec.bipv },
      maxGeo: rec.maxGeo,
      maxPv: rec.maxPv,
      required: rec.required
    };
    homePreview = { geo: rec.geo, pv: rec.pv, bapv: rec.bapv, bipv: rec.bipv };
    renderHomeResult();
    setText("resModeLabel", cond.mode === "economics" ? "경제성 중심" : "초기 투자비 중심");
    showHomeStep("result");
  }

  function niceCeil(x) {
    if (!Number.isFinite(x) || x <= 0) return 10;
    var mag = Math.pow(10, Math.floor(Math.log10(x)));
    var stepSize = mag / 2;
    return Math.ceil(x / stepSize - 1e-9) * stepSize;
  }

  function capInputMarkup(prefix, label, unit, withSlider) {
    var html = "";
    if (withSlider) {
      html += "<input type=\"range\" class=\"slider\" id=\"" + prefix + "Range\" aria-label=\"" + label + " (" + unit + ") 슬라이더\" />";
      html += "<div class=\"slider-scale\" aria-hidden=\"true\"><span>0</span><span id=\"" + prefix + "Max\"></span></div>";
    }
    html += "<div class=\"equip-exact\"><label for=\"" + prefix + "Input\">" + (withSlider ? "직접 입력" : label) + "</label>";
    html += "<div class=\"exact-input\"><input type=\"number\" id=\"" + prefix + "Input\" inputmode=\"decimal\" min=\"0\" step=\"0.1\" /><span class=\"unit\">" + unit + "</span></div></div>";
    return html;
  }

  function renderHomeResult() {
    var resultEl = document.getElementById("optimizerResult");
    if (!resultEl || !homeRec) return;
    var r = homeRec;
    var hasFacade = r.rec.bapv > 0.01 || r.rec.bipv > 0.01;
    var html = "";
    html += "<section class=\"result\" aria-labelledby=\"resTitle\">";
    html += "<div class=\"result-head\"><h2 class=\"panel-title\" id=\"resTitle\">추천 조합</h2><span class=\"state-badge\" id=\"resState\">추천안</span></div>";
    html += "<p class=\"result-stale\" id=\"resStale\" hidden>입력 조건이 바뀌었습니다. ‘조건 수정’에서 ‘최적값 분석’을 다시 눌러 주세요.</p>";
    html += "<div class=\"kpi-grid\">";
    html += "<div class=\"kpi\"><span class=\"kpi-label\">예상 자립률</span><span class=\"kpi-value\"><strong id=\"resRate\">—</strong><span class=\"kpi-unit\">%</span></span><span class=\"kpi-sub\" id=\"resRateSub\"></span></div>";
    html += "<div class=\"kpi\"><span class=\"kpi-label\">추가 투자비</span><span class=\"kpi-value\"><strong id=\"resCost\">—</strong><span class=\"kpi-unit\" id=\"resCostUnit\"></span></span><span class=\"kpi-sub\" id=\"resCostSub\"></span></div>";
    html += "</div>";
    html += "<p class=\"kpi-note\" id=\"resCostNote\">지열·태양광 설비비 합계, 취득세 경감 전 금액입니다.</p>";

    html += "<div class=\"plan\">";
    html += "<div class=\"equip-head\"><h3 class=\"equip-title\">설치 위치</h3><span class=\"plan-scale\" id=\"planScale\"></span></div>";
    html += "<div class=\"plan-views\" role=\"group\" aria-label=\"3D 표시\"><button type=\"button\" class=\"view-btn\" data-view=\"heat\" aria-pressed=\"false\">일사량</button><button type=\"button\" class=\"view-btn\" data-view=\"install\" aria-pressed=\"false\">설치 위치</button></div>";
    html += "<div class=\"plan-figure model-view\" id=\"planFigure\"><canvas id=\"planCanvas\" tabindex=\"0\" role=\"img\" aria-label=\"대지·건물·설치 위치 3D. 좌우로 끌어 돌려 볼 수 있습니다.\"></canvas><p class=\"model-empty\" id=\"planEmpty\" hidden>대지면적을 넣거나 건물 형상을 자동 분석하면 3D 배치가 나타납니다.</p><p class=\"plan-progress\" id=\"planProgress\" hidden></p></div>";
    html += "<div class=\"plan-legend\" id=\"planLegend\" aria-hidden=\"true\"></div>";
    html += "<dl class=\"metric-list solar-stats\" id=\"solarStats\"></dl>";
    html += "<p class=\"equip-limit\" id=\"solarNote\"></p>";
    html += "<p class=\"equip-limit\" id=\"planNote\"></p>";
    html += "</div>";

    html += "<div class=\"equip\">";
    html += "<div class=\"equip-head\"><h3 class=\"equip-title\">지열</h3><span class=\"equip-value\"><strong id=\"resGeoVal\">—</strong> kW</span></div>";
    html += "<p class=\"equip-sub\" id=\"resGeoSub\"></p>";
    html += "<div class=\"bore\">";
    html += "<div class=\"bore-row\"><span>천공 간격</span><span class=\"spacing\" role=\"group\" aria-label=\"천공 간격\">" + BOREHOLE_SPACINGS.map(function (sp) { return "<button type=\"button\" class=\"spacing-btn\" data-spacing=\"" + sp + "\" aria-pressed=\"false\">" + sp + "m</button>"; }).join("") + "</span></div>";
    html += "<dl class=\"metric-list\" id=\"resBore\"></dl>";
    html += "<p class=\"equip-limit\" id=\"resBoreNote\"></p>";
    html += "</div>";
    html += capInputMarkup("resGeo", "지열 용량", "kW", true);
    html += "<p class=\"equip-limit\" id=\"resGeoLimit\"></p>";
    html += "</div>";

    html += "<div class=\"equip\">";
    html += "<div class=\"equip-head\"><h3 class=\"equip-title\">옥상 태양광</h3><span class=\"equip-value\"><strong id=\"resPvVal\">—</strong> kWp</span></div>";
    html += "<p class=\"equip-sub\" id=\"resPvSub\"></p>";
    html += capInputMarkup("resPv", "옥상 태양광 용량", "kWp", true);
    html += "<p class=\"equip-limit\" id=\"resPvLimit\"></p>";
    html += "</div>";

    if (hasFacade) {
      html += "<div class=\"equip equip-facade\">";
      html += "<div class=\"equip-head\"><h3 class=\"equip-title\">건물 외피 태양광</h3></div>";
      html += "<p class=\"equip-sub\">옥상이 부족해 벽면·창호 등에 붙이는 태양광(BAPV·BIPV)으로 채운 양입니다. 옥상 설치 면적에는 포함되지 않습니다.</p>";
      html += capInputMarkup("resBapv", "BAPV", "kWp", false);
      html += "<p class=\"equip-sub\" id=\"resBapvSub\"></p>";
      html += capInputMarkup("resBipv", "BIPV", "kWp", false);
      html += "<p class=\"equip-sub\" id=\"resBipvSub\"></p>";
      html += "</div>";
    }

    html += "<details class=\"result-more\"><summary>세부 지표</summary><dl class=\"metric-list\" id=\"resMetrics\"></dl></details>";
    html += "<div class=\"result-actions\">";
    html += "<button type=\"button\" class=\"btn\" id=\"resResetBtn\">원래 추천안으로 되돌리기</button>";
    html += "<button type=\"button\" class=\"btn btn-primary\" id=\"resApplyBtn\">상세 분석에 반영</button>";
    html += "</div>";
    html += "<p class=\"field-hint\" id=\"resApplyHint\">반영 전까지 슬라이더 값은 미리보기이며, 상세 입력과 저장 데이터는 바뀌지 않습니다.</p>";
    html += "<div class=\"apply-status\" id=\"resApplyStatus\" role=\"status\" hidden></div>";
    html += "<p class=\"disclaimer\">현재 가정(설비 단가, 1차에너지 환산, 설치 면적 환산 등)에 따른 개략 추천안입니다. 시공 가능성이나 인증 등급을 보장하지 않습니다.</p>";
    html += "</section>";
    if (planViewer) { planViewer.destroy(); planViewer = null; }
    planSceneKey = "";
    resultEl.innerHTML = html;

    configureCapSlider("resGeo", r.maxGeo > 0 ? Math.max(r.maxGeo, r.rec.geo) : Math.max(r.rec.geo, r.required / SLIDER_GEO_KWH_PER_KW));
    configureCapSlider("resPv", r.maxPv > 0 ? Math.max(r.maxPv, r.rec.pv) : Math.max(r.rec.pv, r.required / SLIDER_PV_KWH_PER_KWP));
    app.querySelectorAll(".view-btn").forEach(function (b) {
      b.addEventListener("click", function () {
        homeView = b.getAttribute("data-view") === "install" ? "install" : "heat";
        updateInstallPlan();
      });
    });
    app.querySelectorAll(".spacing-btn").forEach(function (b) {
      b.addEventListener("click", function () {
        var sp = parseFloat(b.getAttribute("data-spacing"));
        if (!Number.isFinite(sp)) return;
        homeSpacing = sp;
        updateInstallPlan();
      });
    });
    bindCapControl("resGeo", "geo");
    bindCapControl("resPv", "pv");
    if (hasFacade) {
      bindCapControl("resBapv", "bapv");
      bindCapControl("resBipv", "bipv");
    }
    var resetBtn = document.getElementById("resResetBtn");
    if (resetBtn) {
      resetBtn.addEventListener("click", function () {
        if (!homeRec) return;
        homePreview = { geo: homeRec.rec.geo, pv: homeRec.rec.pv, bapv: homeRec.rec.bapv, bipv: homeRec.rec.bipv };
        syncCapControls();
        updateHomePreview();
      });
    }
    var applyBtn = document.getElementById("resApplyBtn");
    if (applyBtn) applyBtn.addEventListener("click", applyHomePreviewToDetail);
    syncCapControls();
    updateHomePreview();
    updateSolarProgress();
  }

  function configureCapSlider(prefix, maxVal) {
    var range = document.getElementById(prefix + "Range");
    var maxEl = document.getElementById(prefix + "Max");
    if (!range) return;
    var max = niceCeil(maxVal);
    range.min = "0";
    range.max = String(max);
    range.step = max > 2000 ? "1" : "0.1";
    if (maxEl) maxEl.textContent = fmtNum(max, 1);
  }

  function capValueText(v) {
    if (!Number.isFinite(v)) return "";
    return String(Math.round(v * 10) / 10);
  }

  function syncCapControls() {
    if (!homePreview) return;
    [["resGeo", "geo"], ["resPv", "pv"], ["resBapv", "bapv"], ["resBipv", "bipv"]].forEach(function (pair) {
      var v = homePreview[pair[1]];
      var range = document.getElementById(pair[0] + "Range");
      var input = document.getElementById(pair[0] + "Input");
      if (range) {
        if (v > parseFloat(range.max)) {
          range.max = String(niceCeil(v));
          var maxEl = document.getElementById(pair[0] + "Max");
          if (maxEl) maxEl.textContent = fmtNum(parseFloat(range.max), 1);
        }
        range.value = v;
        setSliderFill(range);
      }
      if (input && document.activeElement !== input) input.value = capValueText(v);
    });
  }

  function bindCapControl(prefix, key) {
    var range = document.getElementById(prefix + "Range");
    var input = document.getElementById(prefix + "Input");
    if (range) {
      range.addEventListener("input", function () {
        if (!homePreview) return;
        var v = parseFloat(range.value);
        if (!Number.isFinite(v) || v < 0) return;
        homePreview[key] = v;
        if (input) input.value = capValueText(v);
        setSliderFill(range);
        updateHomePreview();
      });
    }
    if (input) {
      input.addEventListener("input", function () {
        if (!homePreview) return;
        var v = input.value === "" ? 0 : parseFloat(input.value);
        if (!Number.isFinite(v) || v < 0) {
          input.setAttribute("aria-invalid", "true");
          return;
        }
        input.removeAttribute("aria-invalid");
        homePreview[key] = v;
        syncCapControls();
        updateHomePreview();
      });
      input.addEventListener("change", function () {
        if (homePreview) input.value = capValueText(homePreview[key]);
        input.removeAttribute("aria-invalid");
      });
    }
  }

  function setText(id, text) {
    var el = document.getElementById(id);
    if (el) el.textContent = text;
  }

  function setHtml(id, html) {
    var el = document.getElementById(id);
    if (el) el.innerHTML = html;
  }

  function isPreviewChanged() {
    if (!homeRec || !homePreview) return false;
    var a = homeRec.rec;
    var b = homePreview;
    return Math.abs(a.geo - b.geo) > 1e-9 || Math.abs(a.pv - b.pv) > 1e-9 || Math.abs(a.bapv - b.bapv) > 1e-9 || Math.abs(a.bipv - b.bipv) > 1e-9;
  }

  function signed(n, digits) {
    var s = fmtNum(Math.abs(n), digits);
    if (Math.abs(n) < Math.pow(10, -digits) / 2) return "±0";
    return (n > 0 ? "+" : "−") + s;
  }

  /** 슬라이더 미리보기 갱신: 기존 계산식으로 자립률·투자비를 다시 구한다 (inputs는 바꾸지 않음) */
  function updateHomePreview() {
    if (!homeRec || !homePreview) return;
    var r = homeRec;
    var p = homePreview;
    var ev = evaluateScenario(r.cond, p);
    var base = evaluateScenario(r.cond, r.rec);
    var changed = isPreviewChanged();
    var target = r.cond.target;

    setText("resRate", Number.isFinite(ev.rate) ? ev.rate.toFixed(2) : "—");
    var rateLines = [];
    if (Number.isFinite(ev.rate)) {
      var gap = ev.rate - target;
      rateLines.push(gap >= -0.005
        ? "목표 " + nowrap(fmtNum(target, 1) + "%") + " 이상"
        : "목표 " + nowrap(fmtNum(target, 1) + "%") + " 미달 " + nowrap("(−" + fmtNum(-gap, 2) + "%p)"));
      if (changed && Number.isFinite(base.rate)) rateLines.push("추천안 대비 " + nowrap(signed(ev.rate - base.rate, 2) + "%p"));
    }
    setHtml("resRateSub", rateLines.map(function (t) { return "<span class=\"kpi-line\">" + t + "</span>"; }).join(""));
    var rateBox = document.getElementById("resRate");
    if (rateBox) rateBox.closest(".kpi").classList.toggle("is-below", Number.isFinite(ev.rate) && ev.rate - target < -0.005);

    var cost = formatEok(ev.totalCost);
    setText("resCost", cost.num);
    setText("resCostUnit", cost.unit);
    var costLines = [nowrap(formatWon(ev.totalCost))];
    if (changed && Number.isFinite(base.totalCost)) costLines.push("추천안 대비 " + nowrap((ev.totalCost - base.totalCost >= 0 ? "+" : "−") + eokText(Math.abs(ev.totalCost - base.totalCost))));
    setHtml("resCostSub", costLines.map(function (t) { return "<span class=\"kpi-line\">" + t + "</span>"; }).join(""));
    var pipeNote = ev.pipeCost > 0.5 ? " 열수송관 " + eokText(ev.pipeCost) + "(투자비산출 입력값)이 포함되어 있습니다." : "";
    setText("resCostNote", "지열·태양광 설비비 합계, 취득세 경감 전 금액입니다." + pipeNote);

    /* 지열 */
    setText("resGeoVal", fmtNum(p.geo, 1));
    setHtml("resGeoSub", nowrap("≈ " + fmtNum(p.geo / KW_PER_USRT, 1) + " USRT") + " · " + nowrap("설비비 " + eokText(p.geo * GEOTHERMAL_WON_PER_KW)));
    var geoLimit = "";
    if (r.maxGeo > 0) {
      geoLimit = "추천 계산의 지열 상한(기존 기준: 대지 " + fmtNum(r.cond.site, 0) + "㎡ 전체·7m 간격) " + fmtNum(r.maxGeo, 1) + " kW";
      if (p.geo > r.maxGeo + 1e-6) geoLimit = "⚠ 상한 초과 · " + geoLimit;
    } else {
      geoLimit = "대지면적을 넣지 않아 추천에서는 지열을 배치하지 않았습니다. 슬라이더로 비교만 할 수 있습니다.";
    }
    setText("resGeoLimit", geoLimit);
    var geoLimitEl = document.getElementById("resGeoLimit");
    if (geoLimitEl) geoLimitEl.classList.toggle("is-warn", r.maxGeo > 0 && p.geo > r.maxGeo + 1e-6);

    /* 옥상 태양광 */
    var pvArea = p.pv / PV_KWP_PER_M2;
    setText("resPvVal", fmtNum(p.pv, 1));
    setHtml("resPvSub", nowrap("예상 설치 면적 ≈ " + fmtNum(pvArea, 0) + "㎡") + " · " + nowrap("설비비 " + eokText(p.pv * PV_WON_PER_KW)));
    var pvLimit = "";
    if (r.maxPv > 0) {
      var usable = r.cond.roof * ROOF_USABLE_RATIO;
      pvLimit = "설치 면적은 모듈 1㎡당 100W 환산값입니다. 옥상면적 " + fmtNum(r.cond.roof, 1) + "㎡ 중 설치 가능 " + fmtNum(usable, 1) + "㎡(70%), 최대 " + fmtNum(r.maxPv, 1) + " kWp";
      if (p.pv > r.maxPv + 1e-6) pvLimit = "⚠ 설치 가능 면적 초과 · " + pvLimit;
    } else {
      pvLimit = "옥상면적을 넣지 않아 추천에서는 옥상 태양광을 배치하지 않았습니다. 설치 면적은 모듈 1㎡당 100W 환산값입니다.";
    }
    setText("resPvLimit", pvLimit);
    var pvLimitEl = document.getElementById("resPvLimit");
    if (pvLimitEl) pvLimitEl.classList.toggle("is-warn", r.maxPv > 0 && p.pv > r.maxPv + 1e-6);

    /* BAPV·BIPV */
    setHtml("resBapvSub", nowrap("설비비 " + eokText(p.bapv * BAPV_WON_PER_KW)));
    setHtml("resBipvSub", nowrap("설비비 " + eokText(p.bipv * BIPV_WON_PER_KW)));

    /* 세부 지표 */
    var rows = [];
    function row(label, value) { rows.push("<div class=\"metric-row\"><dt>" + label + "</dt><dd>" + nowrap(value) + "</dd></div>"); }
    row("1차에너지 생산량", Number.isFinite(ev.production) ? fmtNum(ev.production, 0) + " kWh/yr" : "—");
    row("1차에너지 소요량", Number.isFinite(ev.required) ? fmtNum(ev.required, 0) + " kWh/yr" : "—");
    row("취득세 절감 추정", ev.taxSave != null && Number.isFinite(ev.taxSave) ? formatWon(ev.taxSave) : "해당 없음");
    row("취득세 경감 적용 투자비", formatWon(ev.costAfterTax));
    row("경제성 분석 기준 투자비", formatWon(ev.econCost));
    row("연간 에너지비용 절감", Number.isFinite(ev.annualSave) ? formatWon(Math.round(ev.annualSave)) + "/yr" : "—");
    row("NPV", Number.isFinite(ev.npv) ? formatWon(Math.round(ev.npv)) : "—");
    row("IRR", Number.isFinite(ev.irr) ? (ev.irr * 100).toFixed(2) + "%" : "—");
    setHtml("resMetrics", rows.join(""));

    updateInstallPlan();

    var state = document.getElementById("resState");
    if (state) {
      state.textContent = changed ? "조정한 값" : "추천안";
      state.classList.toggle("is-changed", changed);
    }
    var resetBtn = document.getElementById("resResetBtn");
    if (resetBtn) resetBtn.disabled = !changed;
    updateHomeStale();
  }

  /** 홈으로 돌아올 때: 상세 탭의 단가·열수송관이 바뀌었을 수 있으므로 미리보기 재계산 */
  function refreshHomePreview() {
    if (homeRec && homePreview) updateHomePreview();
  }

  function updateHomeStale() {
    var stale = document.getElementById("resStale");
    var applyBtn = document.getElementById("resApplyBtn");
    if (!stale || !homeRec) return;
    var isStale = !sameConditions(homeRec.cond, getHomeConditions());
    stale.hidden = !isStale;
    if (applyBtn) applyBtn.disabled = isStale;
  }

  /** '상세 분석에 반영': 기존 '이 결과를 투자비산출에 반영'과 같은 방식으로 inputs·DOM에 쓴다 */
  function applyHomePreviewToDetail() {
    if (!homeRec || !homePreview) return;
    var cond = homeRec.cond;
    var geo = homePreview.geo;
    var pv = homePreview.pv;
    var bapv = homePreview.bapv;
    var bipv = homePreview.bipv;
    inputs.areaM2 = cond.area;
    inputs.householdCount = cond.households;
    inputs.avgDedicatedAreaM2 = cond.avgArea;
    inputs.primaryEnergySafetyFactor = cond.safety;
    inputs.geothermalCapacityKw = geo;
    inputs.solarPvKwp = pv;
    inputs.solarBapvKwp = bapv > 0.01 ? bapv : "";
    inputs.solarBipvKwp = bipv > 0.01 ? bipv : "";
    inputs.checkGeothermal = geo > 0;
    inputs.checkPv = pv > 0;
    inputs.checkBapv = bapv > 0.01;
    inputs.checkBipv = bipv > 0.01;
    inputs.geothermalOptimize = cond.geoOpt;
    inputs.checkDistrictHeating = cond.district;
    function setVal(id, v) {
      var el = document.getElementById(id);
      if (el) el.value = v;
    }
    setVal("areaM2", cond.area);
    setVal("householdCount", cond.households);
    setVal("avgDedicatedAreaM2", cond.avgArea);
    setVal("primaryEnergySafetyFactor", cond.safety);
    setVal("geothermalCapacityKw", geo);
    setVal("solarPvKwp", pv);
    setVal("solarBapvKwp", bapv > 0.01 ? bapv : "");
    setVal("solarBipvKwp", bipv > 0.01 ? bipv : "");
    [["checkGeothermal", "renewableRowGeothermal", geo > 0], ["checkPv", "renewableRowPv", pv > 0], ["checkBapv", "renewableRowBapv", bapv > 0.01], ["checkBipv", "renewableRowBipv", bipv > 0.01]].forEach(function (arr) {
      var check = document.getElementById(arr[0]);
      var row = document.getElementById(arr[1]);
      if (check) check.checked = arr[2];
      if (row) row.style.display = arr[2] ? "block" : "none";
    });
    var geoOptTab2 = document.getElementById("geothermalOptimize");
    if (geoOptTab2) geoOptTab2.checked = !!inputs.geothermalOptimize;
    var checkDistrictEl = document.getElementById("checkDistrictHeating");
    if (checkDistrictEl) checkDistrictEl.checked = !!inputs.checkDistrictHeating;
    refreshAll();
    syncHomeFromInputs(true);
    var status = document.getElementById("resApplyStatus");
    if (status) {
      status.hidden = false;
      status.innerHTML = "<span>상세 분석에 반영했습니다. 저장하려면 저장·불러오기 메뉴를 이용하세요.</span> <button type=\"button\" class=\"btn btn-small\" id=\"resGotoDetailBtn\">투자비산출 보기</button>";
      var go = document.getElementById("resGotoDetailBtn");
      if (go) go.addEventListener("click", function () { showTab(1); });
    }
  }

  /* ───────── 설치 위치 (개략 배치도) ─────────
   * 지열: 대지를 정사각형으로 보고, 건물이 앉은 곳을 뺀 나머지에 간격 s로 천공을 격자 배치(1공당 3 USRT).
   *       추천 계산의 지열 상한(getMaxGeoKwFromSite: 대지 전체·7m 간격)은 바꾸지 않고, 여기서는 배치를 보여 주기만 한다.
   * 태양광: 옥상 설치 면적(모듈 1㎡당 100W 환산)을 건물 윤곽 안에 남쪽부터 채워 표시한다. */
  var BOREHOLE_SPACINGS = [5, 6, 7];
  var BOREHOLE_USRT = 3;
  var BOREHOLE_CLEARANCE_M = 1;
  var homeSpacing = 7;

  /** 배치도용 건물 모양: 대지(0..L, y는 북쪽이 +) 가운데에 놓은 사각형 목록 */
  function planBuildingShape(L) {
    var fp = getHomeFootprint();
    if (!Number.isFinite(fp) || fp <= 0) return null;
    var plan = homeModel && homeModel.analyzed ? homeModel.model.footprintPlan : null;
    var rects = [];
    var inside;
    if (plan && plan.rows && plan.rows.length) {
      var w = plan.maxX - plan.minX, h = plan.maxY - plan.minY;
      var ox = (L - w) / 2 - plan.minX, oy = (L - h) / 2 - plan.minY;
      var prevKey = null;
      var open = [];
      plan.rows.forEach(function (runs, j) {
        var key = runs.map(function (r) { return r[0].toFixed(3) + ":" + r[1].toFixed(3); }).join("|");
        var y0 = plan.minY + j * plan.cell + oy;
        if (key === prevKey) {
          open.forEach(function (r) { r.y1 = y0 + plan.cell; });
        } else {
          open = runs.map(function (r) { return { x0: r[0] + ox, x1: r[1] + ox, y0: y0, y1: y0 + plan.cell }; });
          open.forEach(function (r) { rects.push(r); });
          prevKey = key;
        }
      });
      inside = function (x, y) {
        var i = Math.floor((x - ox - plan.minX) / plan.cell), j = Math.floor((y - oy - plan.minY) / plan.cell);
        return i >= 0 && j >= 0 && i < plan.nx && j < plan.ny && plan.grid[j * plan.nx + i] === 1;
      };
      return { rects: rects, inside: inside, area: fp, fromModel: true, oversize: w > L || h > L, ox: ox, oy: oy };
    }
    var rw = Math.min(L * 0.92, Math.sqrt(fp * 2.5));
    var rh = fp / rw;
    var oversize = rh > L * 0.92;
    if (oversize) rh = L * 0.92;
    var r0 = { x0: (L - rw) / 2, x1: (L + rw) / 2, y0: (L - rh) / 2, y1: (L + rh) / 2 };
    return {
      rects: [r0],
      inside: function (x, y) { return x >= r0.x0 && x <= r0.x1 && y >= r0.y0 && y <= r0.y1; },
      area: fp,
      fromModel: false,
      oversize: oversize || fp > L * L
    };
  }

  /** 천공 배치: 간격 s 격자 중 건물(+이격 1m) 밖 자리 */
  function planBoreholes(L, s, shape) {
    var n = Math.floor(L / s);
    if (n < 1) return [];
    var off = (L - (n - 1) * s) / 2;
    var c = BOREHOLE_CLEARANCE_M;
    var pts = [];
    for (var j = 0; j < n; j++) {
      for (var i = 0; i < n; i++) {
        var x = off + i * s, y = off + j * s;
        if (shape && (shape.inside(x, y) || shape.inside(x - c, y) || shape.inside(x + c, y) || shape.inside(x, y - c) || shape.inside(x, y + c))) continue;
        pts.push([x, y, (x - L / 2) * (x - L / 2) + (y - L / 2) * (y - L / 2)]);
      }
    }
    /* 건물(대지 가운데)에 가까운 자리부터 쓴다: 배관이 짧아지는 쪽 */
    pts.sort(function (a, b) { return a[2] - b[2]; });
    return pts;
  }

  function boreholeKw() {
    return BOREHOLE_USRT * KW_PER_USRT;
  }

  function updateInstallPlan() {
    var fig = document.getElementById("planFigure");
    if (!fig || !homeRec || !homePreview) return;
    var r = homeRec;
    var p = homePreview;
    var site = r.cond.site;
    var s = homeSpacing;
    app.querySelectorAll(".spacing-btn").forEach(function (b) {
      var on = parseFloat(b.getAttribute("data-spacing")) === s;
      b.classList.toggle("is-active", on);
      b.setAttribute("aria-pressed", on ? "true" : "false");
    });
    app.querySelectorAll(".view-btn").forEach(function (b) {
      var on = b.getAttribute("data-view") === homeView;
      b.classList.toggle("is-active", on);
      b.setAttribute("aria-pressed", on ? "true" : "false");
    });
    var need = p.geo > 1e-9 ? Math.ceil(p.geo / boreholeKw() - 1e-9) : 0;
    var rows = [];
    function row(label, value) { rows.push("<div class=\"metric-row\"><dt>" + label + "</dt><dd>" + value + "</dd></div>"); }
    row("필요 천공", nowrap(fmtNum(need, 0) + "공") + " <span class=\"metric-muted\">" + nowrap("(1공 " + BOREHOLE_USRT + " USRT ≈ " + fmtNum(boreholeKw(), 1) + " kW)") + "</span>");

    var L = site > 0 ? Math.sqrt(site) : NaN;
    var shape = site > 0 ? planBuildingShape(L) : null;
    var pts = site > 0 ? planBoreholes(L, s, shape) : [];
    var used = Math.min(need, pts.length);
    if (site > 0) {
      var free = Math.max(0, site - (shape ? shape.area : 0));
      row("천공 가능 부지", nowrap(fmtNum(free, 0) + "㎡") + " <span class=\"metric-muted\">" + nowrap(shape ? "(대지 − 건축면적)" : "(대지 전체)") + "</span>");
      row("배치 가능", nowrap(fmtNum(pts.length, 0) + "공") + " · " + nowrap("최대 " + fmtNum(pts.length * boreholeKw(), 0) + " kW"));
    } else {
      row("배치 가능", "<span class=\"metric-muted\">대지면적 필요</span>");
    }
    setHtml("resBore", rows.join(""));
    var note = "";
    var warn = site > 0 && need > pts.length;
    if (!(site > 0)) note = "대지면적을 넣으면 천공 배치를 계산합니다.";
    else if (warn) note = "⚠ " + s + "m 간격이면 " + fmtNum(need - pts.length, 0) + "공이 모자랍니다. 간격을 줄이거나 대지면적·건축면적을 확인해 주세요.";
    else if (need > 0) note = s + "m 간격으로 " + fmtNum(pts.length, 0) + "자리 중 " + fmtNum(used, 0) + "공을 씁니다.";
    else note = "지열을 넣지 않았습니다.";
    if (site > 0 && !shape) note += " 건축면적을 몰라 대지 전체에 배치했습니다(형상 자동 분석 필요).";
    var noteEl = document.getElementById("resBoreNote");
    if (noteEl) {
      noteEl.textContent = note;
      noteEl.classList.toggle("is-warn", warn);
    }

    /* 일사 분석 결과로 태양광·BAPV·BIPV 위치 고르기 */
    var solar = homeModel && homeModel.analyzed && homeModel.solar ? homeModel.solar : null;
    var sel = solar && solar.result ? selectSolarCells(solar.result.cells, p.pv / PV_KWP_PER_M2, p.bapv / PV_KWP_PER_M2, p.bipv / PV_KWP_PER_M2) : null;
    renderSolarStats(solar, sel, p);
    renderPlanLegend(solar);

    var scene = buildPlanScene(L, shape, pts, used, solar && solar.result ? solar.result : null, sel);
    if (!planViewer) {
      var canvas = document.getElementById("planCanvas");
      if (canvas && window.SEViewer3D) planViewer = window.SEViewer3D.create(canvas);
    }
    var sceneKey = [site, s, used, homeView, solar && solar.result ? 1 : 0, sel ? sel.key : ""].join("|");
    if (planViewer && sceneKey !== planSceneKey) {
      planSceneKey = sceneKey;
      planViewer.setModel(scene);
    }
    var empty = document.getElementById("planEmpty");
    if (empty) empty.hidden = !!(scene && scene.polygons.length);

    var planNote = "";
    if (site > 0) planNote += "대지를 " + fmtNum(L, 1) + "m 정사각형으로 보고 건물을 가운데 둔 개략도입니다. 천공은 건물에서 " + BOREHOLE_CLEARANCE_M + "m 띄웠고, 깊이·지반 조건은 반영하지 않았습니다.";
    if (shape && shape.oversize) planNote += " 건물 외곽이 정사각형 가정 대지보다 큽니다.";
    if (sel) planNote += " 태양광·BAPV·BIPV는 연간 일사량이 많은 셀부터 골랐습니다(모듈 1㎡당 100W 환산).";
    setText("planNote", planNote);
    setText("planScale", site > 0 ? fmtNum(L, 0) + "m × " + fmtNum(L, 0) + "m" : "");
  }

  /* ───────── 일사·음영 분석 연결 ───────── */
  var SOLAR_SUIT_RATIO = 0.6;      /* 설치 적합: 무음영 수평면 연간 일사량의 60% 이상 */
  var HEAT_MIN_RATIO = 0.25;       /* 색 범위: 25%(보라) ~ 100%(빨강) */
  var planViewer = null;
  var planSceneKey = "";
  var homeView = "heat";

  function startSolarAnalysis() {
    if (!homeModel || !window.SESolar) return;
    if (homeModel.solar && homeModel.solar.job) homeModel.solar.job.cancel();
    var target = homeModel;
    target.solar = { progress: 0, result: null, job: null };
    target.solar.job = window.SESolar.analyze(target.model, {
      onProgress: function (f) {
        target.solar.progress = f;
        if (homeModel === target) updateSolarProgress();
      },
      onDone: function (res) {
        target.solar.result = res;
        target.solar.job = null;
        if (homeModel === target) {
          updateSolarProgress();
          planSceneKey = "";
          updateInstallPlan();
        }
      }
    });
  }

  function updateSolarProgress() {
    var el = document.getElementById("planProgress");
    if (!el) return;
    var solar = homeModel && homeModel.analyzed ? homeModel.solar : null;
    if (solar && !solar.result) {
      el.hidden = false;
      el.textContent = "일사·음영 분석 중… " + Math.round(solar.progress * 100) + "%";
    } else {
      el.hidden = true;
    }
  }

  function cellArea(c, kind) {
    if (kind === "roof") return c.kind === "roof" ? c.area : 0;
    if (c.kind !== "wall") return 0;
    return kind === "window" ? c.area * c.windowFrac : c.area * (1 - c.windowFrac);
  }

  /** 일사량이 많은 셀부터 필요한 면적만큼 고른다 */
  function selectSolarCells(cells, pvArea, bapvArea, bipvArea) {
    function pick(kind, need) {
      var out = { set: {}, area: 0, energy: 0, count: 0 };
      if (!(need > 0)) return out;
      var list = [];
      cells.forEach(function (c, i) { var a = cellArea(c, kind); if (a > 1e-6) list.push([i, a]); });
      list.sort(function (x, y) { return cells[y[0]].annual - cells[x[0]].annual; });
      for (var k = 0; k < list.length && out.area < need - 1e-6; k++) {
        var take = Math.min(list[k][1], need - out.area);
        out.set[list[k][0]] = true;
        out.area += take;
        out.energy += take * cells[list[k][0]].annual;
        out.count++;
      }
      out.short = Math.max(0, need - out.area);
      return out;
    }
    var pv = pick("roof", pvArea);
    var bapv = pick("wall", bapvArea);
    var bipv = pick("window", bipvArea);
    return { pv: pv, bapv: bapv, bipv: bipv, key: [pv.count, bapv.count, bipv.count, Math.round(pv.area), Math.round(bapv.area), Math.round(bipv.area)].join(",") };
  }

  function solarSums(cells, kind) {
    var area = 0, energy = 0, suit = 0;
    cells.forEach(function (c) {
      var a = cellArea(c, kind);
      if (!a) return;
      area += a;
      energy += a * c.annual;
      if (c.ratio >= SOLAR_SUIT_RATIO) suit += a;
    });
    return { area: area, mean: area > 0 ? energy / area : NaN, suit: suit };
  }

  function renderSolarStats(solar, sel, p) {
    var el = document.getElementById("solarStats");
    if (!el) return;
    if (!solar) {
      el.innerHTML = "<div class=\"metric-row\"><dt>일사·음영 분석</dt><dd><span class=\"metric-muted\">건물 형상 자동 분석 후</span></dd></div>";
      return;
    }
    if (!solar.result) {
      el.innerHTML = "<div class=\"metric-row\"><dt>일사·음영 분석</dt><dd><span class=\"metric-muted\">계산 중</span></dd></div>";
      return;
    }
    var res = solar.result;
    var ref = res.reference;
    function kwh(v) { return Number.isFinite(v) ? nowrap(fmtNum(v, 0) + " kWh/㎡·yr") + " <span class=\"metric-muted\">" + nowrap("(" + fmtNum(v / ref * 100, 0) + "%)") + "</span>" : "—"; }
    function selRow(label, x) {
      if (!x || !(x.area > 0)) return null;
      var txt = nowrap(fmtNum(x.area, 0) + "㎡") + " · 평균 " + kwh(x.energy / x.area);
      if (x.short > 0.5) txt += " <span class=\"metric-warn\">" + nowrap("(" + fmtNum(x.short, 0) + "㎡ 부족)") + "</span>";
      return [label, txt];
    }
    var roof = solarSums(res.cells, "roof");
    var wall = solarSums(res.cells, "wall");
    var win = solarSums(res.cells, "window");
    var rows = [];
    rows.push(["옥상 평균 일사", kwh(roof.mean)]);
    var r1 = selRow("옥상 태양광 위치", sel && sel.pv);
    if (r1) rows.push(r1);
    rows.push(["옥상 설치 적합 면적", nowrap(fmtNum(roof.suit, 0) + "㎡") + " / " + nowrap(fmtNum(roof.area, 0) + "㎡")]);
    rows.push(["외벽 적합 면적(BAPV)", nowrap(fmtNum(wall.suit, 0) + "㎡") + " / " + nowrap(fmtNum(wall.area, 0) + "㎡")]);
    rows.push(["창 적합 면적(BIPV)", nowrap(fmtNum(win.suit, 0) + "㎡") + " / " + nowrap(fmtNum(win.area, 0) + "㎡")]);
    var r2 = selRow("BAPV 위치", sel && sel.bapv);
    if (r2) rows.push(r2);
    var r3 = selRow("BIPV 위치", sel && sel.bipv);
    if (r3) rows.push(r3);
    el.innerHTML = metricRows(rows);
    setText("solarNote", "서울(북위 37.57°) 매월 1·16일 × 24시간 = " + res.sunCount + "개 태양 위치(해가 뜬 " + res.sunUp + "개)와 하늘 " + res.skyCount + "방향으로 다른 동·옥탑까지 포함한 음영을 계산했습니다. 수평면 연간 " + fmtNum(ref, 0) + " kWh/㎡(직달·산란 반반)를 기준으로 한 개략값이고, 셀은 옥상 약 " + fmtNum(res.roofCell, 1) + "m·외벽 약 " + fmtNum(res.wallCell, 1) + "m입니다. 적합 면적은 기준의 " + Math.round(SOLAR_SUIT_RATIO * 100) + "% 이상인 곳입니다. 모델의 +y를 북쪽으로 보았고, 추천 용량·발전량(기존 계산식)에는 반영하지 않습니다.");
  }

  function renderPlanLegend(solar) {
    var el = document.getElementById("planLegend");
    if (!el) return;
    var bh = "<span><i class=\"sw sw-bh\"></i>지열 천공</span><span><i class=\"sw sw-bh-free\"></i>남는 자리</span>";
    if (homeView === "heat" && solar && solar.result) {
      el.innerHTML = "<span class=\"heat-legend\"><span class=\"heat-lo\">적음 " + fmtNum(HEAT_MIN_RATIO * solar.result.reference, 0) + "</span><i class=\"heat-bar\"></i><span class=\"heat-hi\">" + fmtNum(solar.result.reference, 0) + "+ kWh/㎡·yr 많음</span></span>" + bh;
    } else {
      el.innerHTML = "<span><i class=\"sw sw-pv\"></i>옥상 태양광</span><span><i class=\"sw sw-bapv\"></i>BAPV</span><span><i class=\"sw sw-bipv\"></i>BIPV</span>" + bh;
    }
  }

  function heatColor(ratio) {
    var t = Math.max(0, Math.min(1, (ratio - HEAT_MIN_RATIO) / (1 - HEAT_MIN_RATIO)));
    var h = 275 * (1 - t) / 360, sat = 0.82, l = 0.56;
    function hue(p, q, x) { if (x < 0) x += 1; if (x > 1) x -= 1; if (x < 1 / 6) return p + (q - p) * 6 * x; if (x < 1 / 2) return q; if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6; return p; }
    var q = l < 0.5 ? l * (1 + sat) : l + sat - l * sat, pp = 2 * l - q;
    return [Math.round(hue(pp, q, h + 1 / 3) * 255), Math.round(hue(pp, q, h) * 255), Math.round(hue(pp, q, h - 1 / 3) * 255)];
  }

  var COLOR_PV = [31, 59, 87];
  var COLOR_BAPV = [42, 125, 140];
  var COLOR_BIPV = [123, 92, 170];
  var COLOR_IDLE_ROOF = [226, 221, 208];
  var COLOR_IDLE_WALL = [214, 218, 221];

  /** 결과 화면 3D 장면: 대지, 건물(셀 색), 천공 */
  function buildPlanScene(L, shape, pts, used, res, sel) {
    var m = homeModel && homeModel.analyzed ? homeModel.model : null;
    var polys = [];
    var groundZ = m && isFinite(m.groundZ) ? m.groundZ : 0;
    /* 대지 좌표(0..L) → 모델 좌표 */
    var ox = 0, oy = 0;
    if (shape && shape.fromModel) { ox = shape.ox; oy = shape.oy; }
    else if (m && m.footprintPlan && L > 0) {
      ox = L / 2 - (m.footprintPlan.minX + m.footprintPlan.maxX) / 2;
      oy = L / 2 - (m.footprintPlan.minY + m.footprintPlan.maxY) / 2;
    }
    if (m) {
      var replaced = {};
      if (res) res.cells.forEach(function (c) { replaced[c.poly] = true; });
      m.polygons.forEach(function (pg, i) {
        if (pg.below || replaced[i]) return;
        var item = { pts: pg.pts, type: pg.type, rooftop: pg.rooftop, openings: res ? [] : pg.openings };
        if (pg.type === "Roof" && !pg.rooftop) { item.layer = -2; item.color = [200, 204, 190]; item.stroke = null; }
        polys.push(item);
      });
      if (res) {
        res.cells.forEach(function (c, i) {
          var color;
          if (homeView === "heat") color = heatColor(c.ratio);
          else if (sel && sel.pv.set[i]) color = COLOR_PV;
          else if (sel && sel.bipv.set[i] && c.windowFrac >= 0.5) color = COLOR_BIPV;
          else if (sel && sel.bapv.set[i]) color = COLOR_BAPV;
          else if (sel && sel.bipv.set[i]) color = COLOR_BIPV;
          else color = c.kind === "roof" ? COLOR_IDLE_ROOF : COLOR_IDLE_WALL;
          polys.push({ pts: c.pts, color: color, stroke: "rgba(16, 33, 46, 0.16)" });
        });
      }
    }
    var ground = null;
    if (L > 0) {
      var z = groundZ;
      ground = [[-ox, -oy, z], [L - ox, -oy, z], [L - ox, L - oy, z], [-ox, L - oy, z]];
      var rad = Math.max(0.5, homeSpacing * 0.2);
      pts.forEach(function (q, i) {
        var cx = q[0] - ox, cy = q[1] - oy;
        var oct = [];
        for (var k = 0; k < 8; k++) oct.push([cx + rad * Math.cos(k * Math.PI / 4), cy + rad * Math.sin(k * Math.PI / 4), z + 0.05]);
        polys.push(i < used
          ? { pts: oct, color: [42, 93, 106], layer: -1, flat: true, stroke: "rgba(16, 33, 46, 0.6)" }
          : { pts: oct, color: [255, 255, 255], alpha: 0.9, layer: -1, flat: true, stroke: "rgba(42, 93, 106, 0.7)" });
      });
      /* 북쪽 표시: 대지 북쪽 경계 밖 삼각형 */
      var a = Math.max(2, L * 0.05);
      polys.push({ pts: [[L / 2 - ox - a * 0.6, L - oy + a * 0.4, z], [L / 2 - ox + a * 0.6, L - oy + a * 0.4, z], [L / 2 - ox, L - oy + a * 1.8, z]], color: [16, 33, 46], layer: -1, flat: true, stroke: null });
    }
    return { polygons: polys, groundZ: groundZ, ground: ground, groundColor: "rgba(214, 224, 200, 0.9)", groundStroke: "rgba(95, 115, 80, 0.9)", yaw: -0.45, pitch: 0.55, zoom: 1.3, autoRotate: false };
  }

  /** 슬롯/프리셋을 불러온 뒤 홈 화면 동기화 (이전 추천 결과는 조건이 달라지므로 지움) */
  function onSlotDataLoaded() {
    syncHomeFromInputs(true);
    homeRec = null;
    homePreview = null;
    var resultEl = document.getElementById("optimizerResult");
    if (resultEl) resultEl.innerHTML = "";
    if (planViewer) { planViewer.destroy(); planViewer = null; }
    showHomeError("");
    showHomeStep("input");
  }

  function updateNpvIrrReport() {
    var data = getProjectionData();
    var cashFlows = data.cashFlows;
    var npvEl = document.getElementById("npvValue");
    var irrEl = document.getElementById("irrValue");
    var tbody = document.getElementById("projectionTableBody");
    var assumptionsEl = document.getElementById("npvIrrAssumptions");

    if (assumptionsEl) {
      assumptionsEl.innerHTML = "자기자본 100% · 할인율 " + (DISCOUNT_RATE * 100) + "% · 물가상승 " + (INFLATION_RATE * 100) + "% · " + PROJECTION_YEARS + "년 · 세율(세전이익 기준) " + (CORPORATE_TAX_RATE * 100) + "%";
    }
    if (npvEl) {
      var npv = calcNPV(cashFlows, DISCOUNT_RATE);
      npvEl.textContent = Number.isFinite(npv) ? formatWon(npv) : "—";
    }
    if (irrEl) {
      var irr = calcIRR(cashFlows);
      irrEl.textContent = Number.isFinite(irr) ? (irr * 100).toFixed(2) + "%" : "—";
    }
    if (tbody) {
      var rows = "";
      for (var y = 0; y <= PROJECTION_YEARS; y++) {
        var label = y === 0 ? "당해년도" : y + "년차";
        var pt = data.preTax[y];
        var tx = data.tax[y];
        var at = data.afterTax[y];
        var pvAt = Number.isFinite(at) ? at / Math.pow(1 + DISCOUNT_RATE, y) : NaN;
        var npvStr = Number.isFinite(pvAt) ? formatWon(Math.round(pvAt)) : "—";
        rows += "<tr><td>" + label + "</td><td>" + (Number.isFinite(pt) ? Math.round(pt).toLocaleString("ko-KR") : "—") + "</td><td>" + (Number.isFinite(tx) ? Math.round(tx).toLocaleString("ko-KR") : "—") + "</td><td>" + (Number.isFinite(at) ? Math.round(at).toLocaleString("ko-KR") : "—") + "</td><td>" + npvStr + "</td></tr>";
      }
      tbody.innerHTML = rows;
    }
  }

  function updateSensitivityTable() {
    var rangeEl = document.getElementById("sensitivityRange");
    var varEl = document.getElementById("sensitivityVariable");
    if (!rangeEl || !varEl) return;
    var range = parseFloat(rangeEl.value, 10);
    if (!Number.isFinite(range) || range < 1 || range > 50) range = 10;
    var variable = varEl.value;
    var mults = [
      1 - range / 100,
      1 - range / 200,
      1,
      1 + range / 200,
      1 + range / 100
    ];
    var pctLabels = [-range, -range / 2, 0, range / 2, range];
    for (var c = 0; c < 5; c++) {
      var colEl = document.getElementById("sensitivityCol" + c);
      if (colEl) colEl.textContent = pctLabels[c] + "%";
    }
    var inv0 = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var tax0 = getAcquisitionTaxSaveAmount();
    if (tax0 == null || !Number.isFinite(tax0)) tax0 = 0;
    var smp0 = parseFloat(inputs.smpWonPerKwh, 10);
    var gas0 = parseFloat(inputs.gasWonPerMj, 10);
    var baseSaves = getEnergySaves({});
    var empty = "—";
    var npvValues = [];
    var irrValues = [];
    function setCell(id, text) {
      var el = document.getElementById(id);
      if (el) el.textContent = text;
    }
    for (var i = 0; i < 5; i++) {
      var m = mults[i];
      var inv = (inv0 != null && Number.isFinite(inv0)) ? inv0 : 0;
      var tax = tax0;
      var smp = Number.isFinite(smp0) ? smp0 : 0;
      var gas = Number.isFinite(gas0) ? gas0 : 0;
      if (variable === "investment") {
        inv = inv * m;
      } else if (variable === "smp") {
        smp = smp * m;
      } else if (variable === "gas") {
        gas = gas * m;
      } else if (variable === "taxSave") {
        tax = tax * m;
      }
      var saves = baseSaves;
      if (variable === "smp" && Number.isFinite(smp0)) {
        saves = getEnergySaves({ smp: smp });
      } else if (variable === "gas" && Number.isFinite(gas0)) {
        saves = getEnergySaves({ gasWonPerMj: gas });
      }
      var totalSave = saves.totalSave;
      var netInv = inv - tax;
      var payback = (totalSave != null && Number.isFinite(totalSave) && totalSave > 0 && netInv >= 0)
        ? (netInv / totalSave)
        : null;
      var proj = getProjectionDataFromParams(inv, tax, totalSave);
      var npv = calcNPV(proj.cashFlows, DISCOUNT_RATE);
      var irr = calcIRR(proj.cashFlows);
      npvValues.push(Number.isFinite(npv) ? npv : null);
      irrValues.push(Number.isFinite(irr) ? irr * 100 : null);
      setCell("sensElec" + i, saves.electricitySave != null && Number.isFinite(saves.electricitySave) ? formatWon(Math.round(saves.electricitySave)) : empty);
      setCell("sensGas" + i, saves.gasSave != null && Number.isFinite(saves.gasSave) ? formatWon(Math.round(saves.gasSave)) : empty);
      setCell("sensTotal" + i, totalSave != null && Number.isFinite(totalSave) ? formatWon(Math.round(totalSave)) : empty);
      setCell("sensPayback" + i, payback != null && Number.isFinite(payback) ? (payback % 1 === 0 ? Math.round(payback) : payback.toFixed(1)) + "년" : empty);
      setCell("sensNpv" + i, Number.isFinite(npv) ? formatWon(Math.round(npv)) : empty);
      setCell("sensIrr" + i, Number.isFinite(irr) ? (irr * 100).toFixed(2) + "%" : empty);
    }
    updateSensitivityCharts(pctLabels, npvValues, irrValues);
  }

  function updateSensitivityCharts(labels, npvValues, irrValues) {
    var npvWrap = document.getElementById("sensitivityNpvChart");
    var irrWrap = document.getElementById("sensitivityIrrChart");
    var npvWrapFinal = document.getElementById("finalSensitivityNpvChart");
    var irrWrapFinal = document.getElementById("finalSensitivityIrrChart");
    if (!npvWrap && !irrWrap && !npvWrapFinal && !irrWrapFinal) return;
    var n = labels.length;
    var w = 320;
    var h = 200;
    var pad = { top: 20, right: 20, bottom: 36, left: 52 };
    var chartW = w - pad.left - pad.right;
    var chartH = h - pad.top - pad.bottom;

    function scaleNpv() {
      var dataMin = Infinity;
      var dataMax = -Infinity;
      for (var i = 0; i < n; i++) {
        var v = npvValues[i];
        if (v != null && Number.isFinite(v)) {
          if (v < dataMin) dataMin = v;
          if (v > dataMax) dataMax = v;
        }
      }
      if (dataMin === Infinity) dataMin = 0;
      if (dataMax === -Infinity) dataMax = 0;
      var axisMax = dataMax * 1.2;
      var axisMin = dataMin - dataMax * 1.2;
      if (dataMax === 0 && dataMin === 0) {
        axisMin = -1;
        axisMax = 1;
      } else if (axisMin >= axisMax) {
        axisMin = dataMin - Math.abs(dataMax - dataMin) || dataMin - 1;
        axisMax = dataMax + Math.abs(dataMax - dataMin) || dataMax + 1;
      }
      return {
        min: axisMin,
        max: axisMax,
        toY: function (v) {
          if (v == null || !Number.isFinite(v)) return pad.top + chartH / 2;
          var t = (v - axisMin) / (axisMax - axisMin);
          return pad.top + chartH * (1 - t);
        }
      };
    }

    function scaleIrr() {
      var dataMin = Infinity;
      var dataMax = -Infinity;
      for (var i = 0; i < n; i++) {
        var v = irrValues[i];
        if (v != null && Number.isFinite(v)) {
          if (v < dataMin) dataMin = v;
          if (v > dataMax) dataMax = v;
        }
      }
      if (dataMin === Infinity) dataMin = 0;
      if (dataMax === -Infinity) dataMax = 10;
      var axisMax = dataMax * 1.2;
      var axisMin = dataMin - dataMax * 1.2;
      if (dataMax === 0 && dataMin === 0) {
        axisMin = 0;
        axisMax = 10;
      } else if (axisMin >= axisMax) {
        var range = Math.abs(dataMax - dataMin) || 5;
        axisMin = dataMin - range;
        axisMax = dataMax + range;
      }
      return {
        min: axisMin,
        max: axisMax,
        toY: function (v) {
          if (v == null || !Number.isFinite(v)) return pad.top + chartH / 2;
          var t = (v - axisMin) / (axisMax - axisMin);
          return pad.top + chartH * (1 - t);
        }
      };
    }

    var npvScale = scaleNpv();
    var irrScale = scaleIrr();
    var barW = Math.max(12, (chartW / n) * 0.5);
    var gap = chartW / n;
    var barX = function (i) { return pad.left + (i + 0.5) * gap - barW / 2; };

    var zeroY = (0 >= npvScale.min && 0 <= npvScale.max)
      ? npvScale.toY(0)
      : (0 >= npvScale.max ? pad.top : pad.top + chartH);

    var svgNpv = '<svg class="sensitivity-svg" viewBox="0 0 ' + w + ' ' + h + '" preserveAspectRatio="xMidYMid meet">';
    svgNpv += '<line x1="' + pad.left + '" y1="' + (pad.top + chartH) + '" x2="' + (w - pad.right) + '" y2="' + (pad.top + chartH) + '" stroke="rgba(255,255,255,0.2)" stroke-width="1"/>';
    svgNpv += '<line x1="' + pad.left + '" y1="' + pad.top + '" x2="' + pad.left + '" y2="' + (pad.top + chartH) + '" stroke="rgba(255,255,255,0.2)" stroke-width="1"/>';
    if (zeroY > pad.top && zeroY < pad.top + chartH) {
      svgNpv += '<line x1="' + pad.left + '" y1="' + zeroY + '" x2="' + (w - pad.right) + '" y2="' + zeroY + '" stroke="rgba(255,255,255,0.15)" stroke-width="1" stroke-dasharray="4,2"/>';
    }
    for (var i = 0; i < n; i++) {
      var v = npvValues[i];
      var yVal = npvScale.toY(v);
      var by = Math.min(yVal, zeroY);
      var bh = Math.abs(yVal - zeroY);
      if (v != null && Number.isFinite(v)) {
        var fill = "var(--color-1)";
        svgNpv += '<rect x="' + barX(i) + '" y="' + by + '" width="' + barW + '" height="' + bh + '" fill="' + fill + '" fill-opacity="0.85" rx="2"/>';
      }
      svgNpv += '<text x="' + (pad.left + (i + 0.5) * gap) + '" y="' + (h - 8) + '" text-anchor="middle" fill="var(--text-soft)" font-size="11">' + labels[i] + '%</text>';
    }
    var npvMin = npvScale.min;
    var npvMax = npvScale.max;
    if (Number.isFinite(npvMin) && Number.isFinite(npvMax)) {
      svgNpv += '<text x="' + (pad.left - 6) + '" y="' + (pad.top + 4) + '" text-anchor="end" fill="var(--text-soft)" font-size="10">' + (npvMax >= 1e8 ? (npvMax / 1e8).toFixed(1) + "억" : Math.round(npvMax).toLocaleString("ko-KR")) + '</text>';
      svgNpv += '<text x="' + (pad.left - 6) + '" y="' + (pad.top + chartH) + '" text-anchor="end" fill="var(--text-soft)" font-size="10">' + (npvMin >= 1e8 || npvMin <= -1e8 ? (npvMin / 1e8).toFixed(1) + "억" : Math.round(npvMin).toLocaleString("ko-KR")) + '</text>';
    }
    svgNpv += '</svg>';
    if (npvWrap) npvWrap.innerHTML = svgNpv;
    if (npvWrapFinal) npvWrapFinal.innerHTML = svgNpv;

    var svgIrr = '<svg class="sensitivity-svg" viewBox="0 0 ' + w + ' ' + h + '" preserveAspectRatio="xMidYMid meet">';
    svgIrr += '<line x1="' + pad.left + '" y1="' + (pad.top + chartH) + '" x2="' + (w - pad.right) + '" y2="' + (pad.top + chartH) + '" stroke="rgba(255,255,255,0.2)" stroke-width="1"/>';
    svgIrr += '<line x1="' + pad.left + '" y1="' + pad.top + '" x2="' + pad.left + '" y2="' + (pad.top + chartH) + '" stroke="rgba(255,255,255,0.2)" stroke-width="1"/>';
    var irrPath = [];
    for (var i = 0; i < n; i++) {
      var v = irrValues[i];
      var y = irrScale.toY(v);
      if (v != null && Number.isFinite(v)) {
        var rx = pad.left + (i + 0.5) * gap;
        irrPath.push(rx + "," + y);
      }
    }
    if (irrPath.length > 1) {
      svgIrr += '<polyline points="' + irrPath.join(" ") + '" fill="none" stroke="var(--color-1)" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>';
    }
    for (var i = 0; i < n; i++) {
      var v = irrValues[i];
      var y = irrScale.toY(v);
      if (v != null && Number.isFinite(v)) {
        svgIrr += '<circle cx="' + (pad.left + (i + 0.5) * gap) + '" cy="' + y + '" r="5" fill="var(--color-1)" stroke="rgba(255,255,255,0.4)" stroke-width="1"/>';
      }
      svgIrr += '<text x="' + (pad.left + (i + 0.5) * gap) + '" y="' + (h - 8) + '" text-anchor="middle" fill="var(--text-soft)" font-size="11">' + labels[i] + '%</text>';
    }
    var irrMin = irrScale.min;
    var irrMax = irrScale.max;
    if (Number.isFinite(irrMin) && Number.isFinite(irrMax)) {
      svgIrr += '<text x="' + (pad.left - 6) + '" y="' + (pad.top + 4) + '" text-anchor="end" fill="var(--text-soft)" font-size="10">' + irrMax.toFixed(1) + '%</text>';
      svgIrr += '<text x="' + (pad.left - 6) + '" y="' + (pad.top + chartH) + '" text-anchor="end" fill="var(--text-soft)" font-size="10">' + irrMin.toFixed(1) + '%</text>';
    }
    svgIrr += '</svg>';
    if (irrWrap) irrWrap.innerHTML = svgIrr;
    if (irrWrapFinal) irrWrapFinal.innerHTML = svgIrr;
  }

  function updateFinalReport() {
    var invBody = document.getElementById("finalReportInvestmentBody");
    var econBody = document.getElementById("finalReportEconomicsBody");
    var sensBody = document.getElementById("finalReportSensitivityBody");
    var sensNote = document.getElementById("finalReportSensitivityNote");
    if (!invBody || !econBody || !sensBody) return;

    function pair(label, value) {
      if (!label && (value == null || value === "")) {
        return "<td class=\"final-report-label\"></td><td class=\"final-report-value\"></td>";
      }
      var v = value != null && value !== "" ? value : "—";
      return "<td class=\"final-report-label\">" + (label || "") + "</td><td class=\"final-report-value\">" + v + "</td>";
    }

    function row2(label1, value1, label2, value2) {
      return "<tr>" + pair(label1, value1) + pair(label2, value2) + "</tr>";
    }

    var area = parseFloat(inputs.areaM2, 10);
    var constructionCost = getConstructionCost();
    var primaryReq = getPrimaryEnergyRequired();
    var primaryProd = calcPrimaryEnergyProduction();
    var selfRate = getSelfSufficiencyRate();
    var grade = getGradeFromSelfSufficiency(selfRate);
    var taxSave = getAcquisitionTaxSaveAmount();
    var totalInv = getTotalEnergyFacilityCost(false, false);
    var costAfterTax = totalInv != null && taxSave != null && Number.isFinite(totalInv) && Number.isFinite(taxSave) ? Math.max(0, totalInv - taxSave) : null;

    var areaStr = Number.isFinite(area) && area >= 0 ? Math.round(area).toLocaleString("ko-KR") + " m²" : null;
    var hhStr = inputs.householdCount ? inputs.householdCount + " 세대" : null;
    var avgAreaStr = inputs.avgDedicatedAreaM2 ? inputs.avgDedicatedAreaM2 + " m²" : null;
    var costStr = constructionCost != null && Number.isFinite(constructionCost) ? formatWon(constructionCost) : null;
    var geoStr = inputs.checkGeothermal && inputs.geothermalCapacityKw ? inputs.geothermalCapacityKw + " kW" : "—";
    var pvStr = inputs.checkPv && inputs.solarPvKwp ? inputs.solarPvKwp + " kWp" : "—";
    var bapvStr = inputs.checkBapv && inputs.solarBapvKwp ? inputs.solarBapvKwp + " kWp" : "—";
    var bipvStr = inputs.checkBipv && inputs.solarBipvKwp ? inputs.solarBipvKwp + " kWp" : "—";
    var primaryReqStr = primaryReq != null && Number.isFinite(primaryReq) ? Math.round(primaryReq).toLocaleString("ko-KR") + " kWh/yr" : null;
    var primaryProdStr = primaryProd != null && Number.isFinite(primaryProd) ? Math.round(primaryProd).toLocaleString("ko-KR") + " kWh/yr" : null;
    var selfRateStr = selfRate != null && Number.isFinite(selfRate) ? selfRate.toFixed(1) + "%" : null;
    var gradeStr = grade != null ? grade + "등급" : null;
    var taxSaveStr = taxSave != null && Number.isFinite(taxSave) ? formatWon(taxSave) : null;
    var totalInvStr = totalInv != null && Number.isFinite(totalInv) ? formatWon(totalInv) : null;
    var costAfterTaxStr = costAfterTax != null && Number.isFinite(costAfterTax) ? formatWon(costAfterTax) : null;

    var invHtml = "";
    invHtml += row2("연면적", areaStr, "세대수", hhStr);
    invHtml += row2("평균 전용면적", avgAreaStr, "", "");
    invHtml += row2("지열 설치용량", geoStr, "PV 설치용량", pvStr);
    invHtml += row2("BAPV 설치용량", bapvStr, "BIPV 설치용량", bipvStr);
    invHtml += row2("1차에너지 소요량", primaryReqStr, "1차에너지생산량", primaryProdStr);
    invHtml += row2("자립률", selfRateStr, "ZEB 등급", gradeStr);
    invBody.innerHTML = invHtml;

    var invTab2 = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var annualSave = getTotalEnergyCostSaveAmount();
    var elecUse = getTotalElectricityUseKwh();
    var gasUse = getTotalGasUseKwh();
    var taxSaveNum = getAcquisitionTaxSaveAmount();
    if (taxSaveNum == null) taxSaveNum = 0;
    var netInv = (invTab2 != null && Number.isFinite(invTab2)) ? invTab2 - taxSaveNum : null;
    var payback = (annualSave != null && Number.isFinite(annualSave) && annualSave > 0 && netInv != null && netInv >= 0) ? (netInv / annualSave) : null;
    var proj = getProjectionData();
    var npv = proj && proj.cashFlows ? calcNPV(proj.cashFlows, DISCOUNT_RATE) : null;
    var irr = proj && proj.cashFlows ? calcIRR(proj.cashFlows) : null;
    var saves = getEnergySaves({});

    var econHtml = "";
    function cell(cls, text, allowEmpty) {
      var v = (text != null && text !== "") ? text : (allowEmpty ? "" : "—");
      return "<td class=\"" + cls + "\">" + v + "</td>";
    }
    function row4(l1, v1, l2, v2) {
      return "<tr>" + cell("final-report-label", l1, true) + cell("final-report-value", v1, false) + cell("final-report-label", l2, true) + cell("final-report-value", v2, false) + "</tr>";
    }
    econHtml += row4(
      "추가 에너지설비 투자비",
      invTab2 != null && Number.isFinite(invTab2) ? formatWon(invTab2) : null,
      "취득세 절감",
      taxSaveNum !== 0 && Number.isFinite(taxSaveNum) ? formatWon(taxSaveNum) : null
    );
    econHtml += row4(
      "연간 전력 사용량",
      elecUse != null && Number.isFinite(elecUse) ? Math.round(elecUse).toLocaleString("ko-KR") + " kWh/yr" : null,
      "연간 가스 사용량",
      gasUse != null && Number.isFinite(gasUse) ? Math.round(gasUse).toLocaleString("ko-KR") + " kWh/yr" : null
    );
    econHtml += row4(
      "전기 단가",
      inputs.smpWonPerKwh ? Number(inputs.smpWonPerKwh).toLocaleString("ko-KR") + " 원/kWh" : null,
      "가스 단가",
      inputs.gasWonPerMj ? Number(inputs.gasWonPerMj).toLocaleString("ko-KR") + " 원/MJ" : null
    );
    econHtml += row4(
      "전력요금 절감",
      saves.electricitySave != null && Number.isFinite(saves.electricitySave) ? formatWon(Math.round(saves.electricitySave)) + "/yr" : null,
      "가스요금 절감",
      saves.gasSave != null && Number.isFinite(saves.gasSave) ? formatWon(Math.round(saves.gasSave)) + "/yr" : null
    );
    econHtml += "<tr>" + cell("final-report-label", "총 에너지비용 절감", true) + cell("final-report-value", annualSave != null && Number.isFinite(annualSave) ? formatWon(Math.round(annualSave)) + "/yr" : null, false) + cell("final-report-label", "간이 투자회수기간", true) + cell("final-report-value", payback != null && Number.isFinite(payback) ? (payback % 1 === 0 ? Math.round(payback) : payback.toFixed(1)) + "년" : null, false) + "</tr>";
    econHtml += "<tr>" + cell("final-report-label", "NPV", true) + cell("final-report-value", npv != null && Number.isFinite(npv) ? formatWon(Math.round(npv)) : null, false) + cell("final-report-label", "IRR", true) + cell("final-report-value", irr != null && Number.isFinite(irr) ? (irr * 100).toFixed(2) + "%" : null, false) + "</tr>";
    econBody.innerHTML = econHtml;

    var rangeEl = document.getElementById("sensitivityRange");
    var varEl = document.getElementById("sensitivityVariable");
    var range = (rangeEl && Number.isFinite(parseFloat(rangeEl.value, 10))) ? parseFloat(rangeEl.value, 10) : 10;
    var variable = varEl ? varEl.value : "investment";
    var varNames = { investment: "투자비", smp: "전기세", gas: "가스요금", taxSave: "취득세절감" };
    var pctLabels = [-range, -range / 2, 0, range / 2, range];
    for (var c = 0; c < 5; c++) {
      var colEl = document.getElementById("finalSensCol" + c);
      if (colEl) colEl.textContent = pctLabels[c] + "%";
    }
    if (sensNote) sensNote.textContent = "변수: " + (varNames[variable] || variable) + ", 범위: ±" + range + "%";

    var mults = [1 - range / 100, 1 - range / 200, 1, 1 + range / 200, 1 + range / 100];
    var inv0 = getTotalEnergyFacilityCost(inputs.geothermalOptimize, true);
    var tax0 = getAcquisitionTaxSaveAmount();
    if (tax0 == null) tax0 = 0;
    var smp0 = parseFloat(inputs.smpWonPerKwh, 10);
    var gas0 = parseFloat(inputs.gasWonPerMj, 10);
    var baseSaves = getEnergySaves({});
    var sensRows = [];
    var sensRowNames = ["전력요금 절감", "가스요금 절감", "총 에너지비용 절감", "간이투자회수 기간", "NPV", "IRR"];
    for (var i = 0; i < 5; i++) {
      var m = mults[i];
      var inv = (inv0 != null && Number.isFinite(inv0)) ? inv0 : 0;
      var tax = tax0;
      var smp = Number.isFinite(smp0) ? smp0 : 0;
      var gas = Number.isFinite(gas0) ? gas0 : 0;
      if (variable === "investment") inv = inv * m;
      else if (variable === "smp") smp = smp * m;
      else if (variable === "gas") gas = gas * m;
      else if (variable === "taxSave") tax = tax * m;
      var savesI = baseSaves;
      if (variable === "smp" && Number.isFinite(smp0)) savesI = getEnergySaves({ smp: smp });
      else if (variable === "gas" && Number.isFinite(gas0)) savesI = getEnergySaves({ gasWonPerMj: gas });
      var totalSave = savesI.totalSave;
      var netInvI = inv - tax;
      var paybackI = (totalSave != null && Number.isFinite(totalSave) && totalSave > 0 && netInvI >= 0) ? (netInvI / totalSave) : null;
      var projI = getProjectionDataFromParams(inv, tax, totalSave);
      var npvI = calcNPV(projI.cashFlows, DISCOUNT_RATE);
      var irrI = calcIRR(projI.cashFlows);
      sensRows.push({
        elec: savesI.electricitySave != null && Number.isFinite(savesI.electricitySave) ? formatWon(Math.round(savesI.electricitySave)) : "—",
        gas: savesI.gasSave != null && Number.isFinite(savesI.gasSave) ? formatWon(Math.round(savesI.gasSave)) : "—",
        total: totalSave != null && Number.isFinite(totalSave) ? formatWon(Math.round(totalSave)) : "—",
        payback: paybackI != null && Number.isFinite(paybackI) ? (paybackI % 1 === 0 ? Math.round(paybackI) : paybackI.toFixed(1)) + "년" : "—",
        npv: Number.isFinite(npvI) ? formatWon(Math.round(npvI)) : "—",
        irr: Number.isFinite(irrI) ? (irrI * 100).toFixed(2) + "%" : "—"
      });
    }
    var sensHtml = "";
    for (var r = 0; r < 6; r++) {
      sensHtml += "<tr><td class=\"final-report-label\">" + sensRowNames[r] + "</td>";
      for (var i = 0; i < 5; i++) {
        var key = ["elec", "gas", "total", "payback", "npv", "irr"][r];
        sensHtml += "<td class=\"final-report-value\">" + sensRows[i][key] + "</td>";
      }
      sensHtml += "</tr>";
    }
    sensBody.innerHTML = sensHtml;
  }

  function openReportPrintWindow() {
    updateFinalReport();
    var reportEl = document.querySelector(".final-report");
    if (!reportEl) return;
    var printContent = "";
    for (var i = 0; i < reportEl.children.length; i++) {
      var c = reportEl.children[i];
      if (c.classList && c.classList.contains("final-report-actions")) continue;
      printContent += c.outerHTML;
    }
    var styleStr = ":root{--bg-deep:#fff;--color-1:#0066cc;--text:#111;--text-soft:#333;}";
    styleStr += "body{background:#fff;color:#111;font-family:'Pretendard',sans-serif;margin:24px;line-height:1.6;}";
    styleStr += ".final-report-main-title{font-size:1.5rem;font-weight:800;margin:0 0 8px 0;color:#111;}";
    styleStr += ".final-report-desc{color:#555;font-size:0.9rem;margin:0 0 24px 0;}";
    styleStr += ".final-report-section{margin-bottom:32px;}";
    styleStr += ".final-report-section-title{font-size:1.05rem;font-weight:700;color:#0066cc;margin:0 0 14px 0;padding-bottom:8px;border-bottom:1px solid #ccc;}";
    styleStr += ".final-report-section-head{display:flex;align-items:center;justify-content:space-between;margin-bottom:14px;}";
    styleStr += ".final-report-section-head .final-report-section-title{margin:0;padding-bottom:8px;border-bottom:1px solid #ccc;}";
    styleStr += ".final-report-copy-btn{display:none;}";
    styleStr += ".final-report-table-wrap{background:#f9f9f9;border-radius:8px;border:1px solid #ddd;padding:4px;overflow-x:auto;}";
    styleStr += ".final-report-table{width:100%;border-collapse:collapse;font-size:0.9rem;}";
    styleStr += ".final-report-table th,.final-report-table td{padding:10px 14px;text-align:left;border-bottom:1px solid #e0e0e0;}";
    styleStr += ".final-report-table thead th{font-weight:700;color:#111;background:#eee;border-bottom:1px solid #ccc;}";
    styleStr += ".final-report-label{font-weight:600;color:#333;white-space:nowrap;}";
    styleStr += ".final-report-value{color:#111;font-weight:500;}";
    styleStr += ".final-report-note{font-size:0.8rem;color:#555;margin:10px 0 0 0;}";
    styleStr += ".sensitivity-charts{display:grid;grid-template-columns:1fr 1fr;gap:24px;margin-top:20px;}";
    styleStr += ".sensitivity-chart-box{background:#f9f9f9;border-radius:8px;border:1px solid #ddd;padding:16px;}";
    styleStr += ".sensitivity-chart-title{font-size:0.95rem;font-weight:700;color:#111;margin:0 0 12px 0;}";
    styleStr += ".sensitivity-chart-svg-wrap{width:100%;min-height:200px;}";
    styleStr += ".sensitivity-svg{width:100%;height:auto;min-height:200px;}";
    var fullHtml = "<!DOCTYPE html><html lang=\"ko\"><head><meta charset=\"utf-8\"><title>최종보고서</title><style>" + styleStr + "</style></head><body><div class=\"final-report\">" + printContent + "</div></body></html>";
    var win = window.open("", "_blank", "width=900,height=900,scrollbars=yes,resizable=yes");
    if (!win) return;
    win.document.open();
    win.document.write(fullHtml);
    win.document.close();
  }

  function downloadFinalReportExcel() {
    if (typeof JSZip === "undefined") {
      alert("엑셀 내보내기를 사용할 수 없습니다. (JSZip 로드 필요)");
      return;
    }
    updateFinalReport();

    function tableBodyToRows(tbody) {
      if (!tbody) return [];
      var rows = [];
      var trs = tbody.querySelectorAll("tr");
      for (var r = 0; r < trs.length; r++) {
        var tds = trs[r].querySelectorAll("td");
        var row = [];
        for (var c = 0; c < tds.length; c++) row.push((tds[c].textContent || "").trim());
        rows.push(row);
      }
      return rows;
    }

    var invBody = document.getElementById("finalReportInvestmentBody");
    var econBody = document.getElementById("finalReportEconomicsBody");
    var sensBody = document.getElementById("finalReportSensitivityBody");
    var sensTable = sensBody ? sensBody.closest("table") : null;
    var sensHeader = [];
    if (sensTable && sensTable.tHead) {
      var ths = sensTable.tHead.querySelectorAll("th");
      for (var i = 0; i < ths.length; i++) sensHeader.push((ths[i].textContent || "").trim());
    }
    var invRows = tableBodyToRows(invBody);
    var econRows = tableBodyToRows(econBody);
    var sensRows = tableBodyToRows(sensBody);

    var rangeEl = document.getElementById("sensitivityRange");
    var varEl = document.getElementById("sensitivityVariable");
    var sensRange = (rangeEl && Number.isFinite(parseFloat(rangeEl.value, 10))) ? parseFloat(rangeEl.value, 10) : 10;
    var sensVar = varEl ? varEl.value : "investment";
    var sensVarNames = { investment: "투자비", smp: "전기세", gas: "가스요금", taxSave: "취득세절감" };
    var sensVarLabel = sensVarNames[sensVar] || sensVar;

    var now = new Date();
    var yy = String(now.getFullYear()).slice(-2);
    var mm = String(now.getMonth() + 1).padStart(2, "0");
    var dd = String(now.getDate()).padStart(2, "0");
    var hh = String(now.getHours()).padStart(2, "0");
    var mi = String(now.getMinutes()).padStart(2, "0");
    var ss = String(now.getSeconds()).padStart(2, "0");
    var filename = yy + mm + dd + "_최종보고서(" + hh + mi + ss + ").xlsm";

    var cellMap = {};
    function set(cell, val) { cellMap[cell] = val != null ? String(val) : ""; }
    if (invRows[0]) { set("B1", invRows[0][1]); set("E1", invRows[0][3]); }
    if (invRows[1]) { set("B2", invRows[1][1]); }
    if (invRows[2]) { set("B4", invRows[2][1]); set("E4", invRows[2][3]); }
    if (invRows[3]) { set("B5", invRows[3][1]); set("E5", invRows[3][3]); }
    if (invRows[4]) { set("B6", invRows[4][1]); set("E6", invRows[4][3]); }
    if (invRows[5]) { set("B7", invRows[5][1]); set("E7", invRows[5][3]); }
    if (econRows[0]) { set("B9", econRows[0][1]); set("E9", econRows[0][3]); }
    if (econRows[1]) { set("B10", econRows[1][1]); set("E10", econRows[1][3]); }
    if (econRows[2]) { set("B11", econRows[2][1]); set("E11", econRows[2][3]); }
    if (econRows[3]) { set("B12", econRows[3][1]); set("E12", econRows[3][3]); }
    if (econRows[4]) { set("B13", econRows[4][1]); set("E13", econRows[4][3]); }
    if (econRows[5]) { set("B14", econRows[5][1]); set("E14", econRows[5][3]); }
    var cols = ["A", "B", "C", "D", "E", "F"];
    for (var c = 1; c < 6 && c < sensHeader.length; c++) set(cols[c] + "16", sensHeader[c]);
    for (var i = 0; i < sensRows.length && i < 6; i++) {
      for (var c = 0; c < 6 && c < sensRows[i].length; c++) set(cols[c] + (17 + i), sensRows[i][c]);
    }
    set("B24", sensVarLabel);
    set("E24", "±" + sensRange + "%");

    function replaceCell(xml, ref, newVal) {
      var esc = newVal.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
      var re = new RegExp('(<c\\s+r="' + ref + '"\\s+s=")(\\d+)"[^>]*>.*?</c>', "g");
      return xml.replace(re, '$1$2" t="inlineStr"><is><t>' + esc + "</t></is></c>");
    }

    fetch("보고서양식.xlsm")
      .then(function (res) {
        if (!res.ok) throw new Error("보고서 양식 파일을 불러올 수 없습니다.");
        return res.arrayBuffer();
      })
      .then(function (buf) { return JSZip.loadAsync(buf); })
      .then(function (zip) {
        return zip.file("xl/worksheets/sheet2.xml").async("string").then(function (xml) {
          var keys = Object.keys(cellMap);
          for (var i = 0; i < keys.length; i++) {
            xml = replaceCell(xml, keys[i], cellMap[keys[i]]);
          }
          zip.file("xl/worksheets/sheet2.xml", xml);
          return zip.generateAsync({
            type: "blob",
            mimeType: "application/vnd.ms-excel.sheet.macroEnabled.12"
          });
        });
      })
      .then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = filename;
        a.style.display = "none";
        document.body.appendChild(a);
        a.click();
        setTimeout(function () {
          document.body.removeChild(a);
          URL.revokeObjectURL(url);
        }, 1000);
      })
      .catch(function (err) {
        alert("엑셀 저장 중 오류: " + (err && err.message ? err.message : String(err)));
      });
  }

  function copySensitivityChartsToClipboard() {
    if (typeof html2canvas === "undefined") {
      alert("이미지 복사 기능을 사용할 수 없습니다. (html2canvas 로드 필요)");
      return;
    }
    var wrap = document.getElementById("finalSensitivityChartsWrap");
    if (!wrap) return;
    var btn = document.getElementById("copyChartsBtn");
    if (btn) btn.disabled = true;

    var clone = wrap.cloneNode(true);
    clone.style.position = "absolute";
    clone.style.left = "-9999px";
    clone.style.top = "0";
    clone.style.width = wrap.offsetWidth + "px";
    var copyRow = clone.querySelector(".final-chart-copy-row");
    if (copyRow) copyRow.parentNode.removeChild(copyRow);
    document.body.appendChild(clone);

    clone.querySelectorAll(".sensitivity-chart-box").forEach(function (box) {
      box.style.background = "#f9f9f9";
      box.style.border = "1px solid #ddd";
    });
    clone.querySelectorAll(".sensitivity-chart-title").forEach(function (t) {
      t.style.color = "#111";
    });
    clone.querySelectorAll(".sensitivity-svg").forEach(function (svg) {
      svg.querySelectorAll("line").forEach(function (l) { l.setAttribute("stroke", "rgba(0,0,0,0.2)"); });
      svg.querySelectorAll("text").forEach(function (t) { t.setAttribute("fill", "#000"); });
      svg.querySelectorAll("rect").forEach(function (r) { r.setAttribute("fill", "#0056b3"); r.removeAttribute("fill-opacity"); });
      svg.querySelectorAll("circle").forEach(function (c) {
        c.setAttribute("fill", "#0056b3");
        c.setAttribute("stroke", "rgba(0,0,0,0.2)");
      });
      svg.querySelectorAll("polyline").forEach(function (p) { p.setAttribute("stroke", "#0056b3"); });
    });

    requestAnimationFrame(function () {
    setTimeout(function () {
      html2canvas(clone, {
        useCORS: true,
        scale: 2,
        backgroundColor: "#ffffff"
      }).then(function (canvas) {
        return new Promise(function (resolve) { canvas.toBlob(resolve, "image/png"); });
      }).then(function (blob) {
        if (!blob) return Promise.reject(new Error("Blob 생성 실패"));
        return navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
      }).then(function () {
        alert("차트 이미지가 클립보드에 복사되었습니다.");
      }).catch(function (err) {
        alert("복사에 실패했습니다: " + (err && err.message ? err.message : "알 수 없는 오류"));
      }).finally(function () {
        document.body.removeChild(clone);
        if (btn) btn.disabled = false;
      });
    }, 100);
    });
  }

  document.addEventListener("click", function (e) {
    if (e.target && e.target.id === "copyChartsBtn") {
      e.preventDefault();
      copySensitivityChartsToClipboard();
    }
  });

  function updateAcquisitionTaxSave() {
    var cost = getConstructionCost();
    var rate = getSelfSufficiencyRate();
    var grade = getGradeFromSelfSufficiency(rate);
    var text = "—";
    if (cost != null && Number.isFinite(cost) && grade != null) {
      var discount = TAX_DISCOUNT_BY_GRADE[grade];
      var save = cost * TAX_RATE_BASE * discount;
      text = formatWon(save);
    }
    var el = document.getElementById("acquisitionTaxSave");
    if (el) el.textContent = text;
    var el2 = document.getElementById("acquisitionTaxSaveTab2");
    if (el2) el2.textContent = text;
    updatePaybackPeriod();
  }

  function updateGrade() {
    // 등급은 자립률 기반으로 취득세 계산에만 사용 (화면 배지 제거됨)
  }

  render();
})();
