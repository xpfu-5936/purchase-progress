<template>
  <div class="app-container">
    <!-- 页面标题+权限提示 -->
    <header class="page-header">
      <h2>西北区域公司采购进度可视化表</h2>
      <p class="header-desc">
        实时跟踪采购项目进度 | 
        <span :style="{ color: editPermission ? '#409EFF' : '#F56C6C' }">
          权限：{{ editPermission ? '可编辑' : '仅查看' }}
        </span>
      </p>
    </header>

    <!-- 功能操作区（筛选+导入导出+新增） -->
    <div class="operation-card">
      <!-- 多条件筛选区 -->
      <div class="filter-group">
        <div class="filter-item">
          <label>采购组织人：</label>
          <select 
            v-model="filterForm.org" 
            class="filter-select"
            @change="handleFilter"
            :disabled="!editPermission"
          >
            <option value="">全部</option>
            <option v-for="(org, key) in orgFullToShort" :key="key">{{ org.short }}</option>
          </select>
        </div>
        <div class="filter-item">
          <label>采购类型：</label>
          <select 
            v-model="filterForm.type" 
            class="filter-select"
            @change="handleFilter"
            :disabled="!editPermission"
          >
            <option value="">全部</option>
            <option value="服务">服务</option>
            <option value="货物">货物</option>
            <option value="工程">工程</option>
          </select>
        </div>
        <div class="filter-item">
          <label>采购方式：</label>
          <select 
            v-model="filterForm.method" 
            class="filter-select"
            @change="handleFilter"
            :disabled="!editPermission"
          >
            <option value="">全部</option>
            <option value="公开招标">公开招标</option>
            <option value="委托询比">委托询比</option>
            <option value="询比采购">询比采购</option>
            <option value="直接采购">直接采购</option>
          </select>
        </div>
        <div class="filter-item">
          <label>责任人：</label>
          <select 
            v-model="filterForm.owner" 
            class="filter-select"
            @change="handleFilter"
            :disabled="!editPermission"
          >
            <option value="">全部</option>
            <option value="万信">万信</option>
            <option value="路文思">路文思</option>
            <option value="李兆铭">李兆铭</option>
          </select>
        </div>
        <div class="filter-item">
          <label>进度状态：</label>
          <select 
            v-model="filterForm.progress" 
            class="filter-select"
            @change="handleFilter"
            :disabled="!editPermission"
          >
            <option value="">全部</option>
            <option v-for="step in progressSteps" :key="step">{{ step }}</option>
          </select>
        </div>
        <button @click="resetFilter" class="reset-filter-btn" :disabled="!editPermission">重置筛选</button>
      </div>

      <!-- 功能按钮区（仅编辑权限可见操作按钮） -->
      <div class="btn-group" v-if="editPermission">
        <label for="excel-upload" class="import-btn label-btn">
          <i class="icon-import">↑</i> 导入Excel
          <input 
            type="file" 
            id="excel-upload" 
            class="excel-file-input"
            accept=".xlsx,.xls,.csv"
            @change="handleExcelImport"
          >
        </label>
        <button @click="exportToExcel" class="export-btn">
          <i class="icon-export">↓</i> 导出Excel
        </button>
        <button @click="addNewRow" class="add-row-btn">
          <i class="icon-add">+</i> 新增采购项目
        </button>
      </div>
    </div>

    <!-- 表格区 -->
    <div class="table-card">
      <!-- 表格统计信息 -->
      <div class="table-stats">
        <span>共 <strong>{{ filteredData.length }}</strong> 个采购项目</span>
        <span v-if="filterForm.org || filterForm.type || filterForm.method || filterForm.owner || filterForm.progress">
          （筛选后：{{ filteredData.length }} 个，
          <a @click="resetFilter" class="reset-link" :disabled="!editPermission" style="cursor: pointer;">显示全部</a>）
        </span>
      </div>
      
      <div class="table-scroll-container">
        <table class="editable-table" ref="tableRef">
          <!-- 表头 -->
          <thead>
            <tr>
              <th 
                v-for="(header, index) in tableHeaders" 
                :key="index"
                :style="{ width: columnWidths[index] + 'px', backgroundColor: headerBgColor, textAlign: 'center' }"
                class="resizable-header"
                @mousedown="(e) => startResize(e, index)"
                :disabled="!editPermission"
              >
                {{ header }}
                <div class="resize-handle" :data-index="index"></div>
              </th>
              <th 
                v-if="editPermission"
                :style="{ width: columnWidths[tableHeaders.length] + 'px', backgroundColor: headerBgColor, textAlign: 'center' }"
                class="resizable-header"
                @mousedown="(e) => startResize(e, tableHeaders.length)"
              >
                操作
                <div class="resize-handle" :data-index="tableHeaders.length"></div>
              </th>
            </tr>
          </thead>
          <!-- 表格内容（全居中+权限控制） -->
          <tbody>
            <tr 
              v-for="(row, rowIndex) in filteredData" 
              :key="rowIndex"
              class="table-row"
              :class="{ 'row-hover': hoverRowIndex === rowIndex && editPermission }"
              @mouseenter="hoverRowIndex = rowIndex"
              @mouseleave="hoverRowIndex = -1"
            >
              <!-- 1. 序号 -->
              <td 
                class="serial-number"
                :style="{ width: columnWidths[0] + 'px', textAlign: 'center' }"
              >
                {{ rowIndex + 1 }}
              </td>

              <!-- 2. 采购组织人（显示简称） -->
              <td 
                :style="{ width: columnWidths[1] + 'px', textAlign: 'center' }"
              >
                <select 
                  v-model="row[1]" 
                  class="select-input"
                  @change="saveDataToLocal"
                  :disabled="!editPermission"
                >
                  <option 
                    v-for="(org, key) in orgFullToShort" 
                    :key="key"
                    :value="key"
                  >
                    {{ org.short }}
                  </option>
                </select>
              </td>

              <!-- 3. 采购项目名称（仅编辑权限可修改） -->
              <td 
                @click="editPermission && startEdit(rowIndex, 2)" 
                :style="{ width: columnWidths[2] + 'px', textAlign: 'center', cursor: editPermission ? 'text' : 'default' }"
              >
                <input
                  v-if="editPermission && activeEdit.row === rowIndex && activeEdit.col === 2"
                  v-model="row[2]"
                  @blur="endEdit"
                  @keyup.enter="endEdit"
                  :id="`input-${rowIndex}-2`"
                  class="edit-input project-name-input"
                  :style="{ textAlign: 'center' }"
                >
                <span v-else class="project-name-span">{{ row[2] }}</span>
              </td>

              <!-- 4. 采购类型 -->
              <td 
                :style="{ width: columnWidths[3] + 'px', textAlign: 'center' }"
              >
                <select 
                  v-model="row[3]" 
                  class="select-input"
                  @change="saveDataToLocal"
                  :disabled="!editPermission"
                >
                  <option value="服务">服务</option>
                  <option value="货物">货物</option>
                  <option value="工程">工程</option>
                </select>
              </td>

              <!-- 5. 采购方式 -->
              <td 
                :style="{ width: columnWidths[4] + 'px', textAlign: 'center' }"
              >
                <select 
                  v-model="row[4]" 
                  class="select-input"
                  @change="saveDataToLocal"
                  :disabled="!editPermission"
                >
                  <option value="公开招标">公开招标</option>
                  <option value="委托询比">委托询比</option>
                  <option value="询比采购">询比采购</option>
                  <option value="直接采购">直接采购</option>
                </select>
              </td>

              <!-- 6. 预算金额 -->
              <td 
                @click="editPermission && startEdit(rowIndex, 5)" 
                :style="{ width: columnWidths[5] + 'px', textAlign: 'center', cursor: editPermission ? 'text' : 'default' }"
              >
                <input
                  v-if="editPermission && activeEdit.row === rowIndex && activeEdit.col === 5"
                  v-model="row[5]"
                  @blur="endEdit"
                  @keyup.enter="endEdit"
                  :id="`input-${rowIndex}-5`"
                  class="edit-input"
                  type="number"
                  step="0.1"
                  :style="{ textAlign: 'center' }"
                >
                <span v-else>{{ row[5] }} 万元</span>
              </td>

              <!-- 7. 责任人 -->
              <td 
                :style="{ width: columnWidths[6] + 'px', textAlign: 'center' }"
              >
                <select 
                  v-model="row[6]" 
                  class="select-input"
                  @change="saveDataToLocal"
                  :disabled="!editPermission"
                >
                  <option value="万信">万信</option>
                  <option value="路文思">路文思</option>
                  <option value="李兆铭">李兆铭</option>
                </select>
              </td>

              <!-- 8. 进度状态（缩小间隔，适配低分辨率） -->
              <td 
                class="progress-td"
                :style="{ width: columnWidths[7] + 'px', textAlign: 'center' }"
              >
                <div class="progress-bar-container">
                  <div
                    v-for="(step, stepIndex) in progressSteps"
                    :key="stepIndex"
                    class="progress-step"
                    :class="{ 
                      'completed': row[7].some(item => item.step === step),
                      'overdue': checkOverdue(row[7], stepIndex)
                    }"
                  >
                    <!-- 仅点击圆点时触发勾选/取消 -->
                    <div 
                      class="step-dot"
                      @click="editPermission && toggleProgressStep(rowIndex, step)"
                      :style="{ cursor: editPermission ? 'pointer' : 'default' }"
                    >
                      <span v-if="row[7].some(item => item.step === step)" class="check-icon">✓</span>
                    </div>
                    <div 
                      class="step-line" 
                      v-if="stepIndex < progressSteps.length - 1"
                      :class="{ 'line-overdue': checkLineOverdue(row[7], stepIndex) }"
                    ></div>
                    <!-- 日期和标签点击不触发勾选 -->
                    <div class="step-label">{{ step }}</div>
                    <div class="step-date">
                      <input
                        type="date"
                        v-if="editPermission && activeEdit.progressRow === rowIndex && activeEdit.progressStep === step"
                        v-model="tempProgressDate"
                        @blur="endProgressDateEdit"
                        @change="endProgressDateEdit"
                        class="date-input-small"
                        :style="{ textAlign: 'center' }"
                      >
                      <span 
                        v-else-if="row[7].find(item => item.step === step)"
                        @click="editPermission && startProgressDateEdit(rowIndex, step)"
                        :style="{ cursor: editPermission ? 'pointer' : 'default' }"
                      >
                        {{ formatDate(row[7].find(item => item.step === step).date) }}
                      </span>
                    </div>
                  </div>
                </div>
              </td>

              <!-- 9. 备注 -->
              <td 
                @click="editPermission && startEdit(rowIndex, 8)" 
                :style="{ width: columnWidths[8] + 'px', textAlign: 'center', cursor: editPermission ? 'text' : 'default' }"
              >
                <input
                  v-if="editPermission && activeEdit.row === rowIndex && activeEdit.col === 8"
                  v-model="row[8]"
                  @blur="endEdit"
                  @keyup.enter="endEdit"
                  :id="`input-${rowIndex}-8`"
                  class="edit-input"
                  :style="{ textAlign: 'center' }"
                >
                <span v-else>{{ row[8] || '-' }}</span>
              </td>

              <!-- 10. 删除行按钮（仅编辑权限可见） -->
              <td 
                v-if="editPermission"
                :style="{ width: columnWidths[9] + 'px', textAlign: 'center' }"
              >
                <button @click="confirmDeleteRow(rowIndex)" class="delete-btn">
                  <i class="icon-delete">×</i> 删除
                </button>
              </td>
            </tr>
            <!-- 无数据提示 -->
            <tr v-if="filteredData.length === 0">
              <td :colspan="editPermission ? 10 : 9" class="no-data">
                暂无匹配的采购项目数据，请调整筛选条件
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>

    <!-- 图表区（表格下方） -->
    <div class="chart-card">
      <h3 class="chart-title">采购项目进度状态分布</h3>
      <div ref="statusChart" class="chart-container"></div>
    </div>

    <!-- 数据提示（本地存储状态） -->
    <div class="storage-tip" v-if="hasStoredData">
      <i class="icon-save">✓</i> 数据已保存至本地，刷新页面不丢失
    </div>

    <!-- 导入/导出加载提示 -->
    <div class="loading-modal" v-if="isLoading">
      <div class="loading-content">
        <div class="loading-spinner"></div>
        <p>{{ loadingText }}</p>
      </div>
    </div>
  </div>
</template>

<script setup>
import { ref, reactive, onMounted, nextTick, watch, onUnmounted, computed } from 'vue'
import * as echarts from 'echarts'
// 导入Excel解析库（需先执行 npm install xlsx）
import * as XLSX from 'xlsx'

// 1. 基础配置：组织人简称映射+权限控制
// 采购组织人：全称→简称映射（按需求简化）
const orgFullToShort = reactive({
  "中节能（甘肃）风力发电有限公司": { short: "甘肃" },
  "中节能（肃北）风力发电有限公司": { short: "肃北" },
  "中节能港建（甘肃）风力发电有限公司": { short: "港建" },
  "中节能（靖远）风力发电有限公司": { short: "靖远" },
  "中节能（天水）风力发电有限公司": { short: "天水" },
  "中节能（天祝）风力发电有限公司": { short: "天祝" },
  "中节能（张掖）风力发电有限公司": { short: "张掖" },
  "中节能（武威）风力发电有限公司": { short: "武威" },
  "中节能（白银）风力发电有限公司": { short: "白银" },
  "中节能（景泰县）风力发电有限公司": { short: "景泰" },
  "中节能（阿克塞县）风力发电有限公司": { short: "阿克塞" },
  "青海东方华路新能源投资有限公司": { short: "东方" },
  "德令哈协力光伏发电有限公司": { short: "协力" },
  "德令哈风扬新能源发电有限公司": { short: "风扬" }
})

// 权限控制（true=可编辑，false=仅查看；可通过URL参数/登录状态动态控制）
const editPermission = ref(false)
// 示例：通过URL参数 ?edit=true 开启编辑权限（实际项目可替换为登录态判断）
const initPermission = () => {
  const urlParams = new URLSearchParams(window.location.search)
  editPermission.value = urlParams.get('edit') === 'true'
}

// 进度步骤（保持原步骤，后续通过样式缩小间隔）
const progressSteps = ref([
  '技术文件', '采购文件', '实施安排', '采购审批',
  '招标公告', '开标', '结果审批', '公示',
  '签报', '合同签订', '合同移交'
])

// 表格表头（无操作列时自动隐藏）
const tableHeaders = ref([
  "序号", "采购组织人", "采购项目名称", "采购类型",
  "采购方式", "预算金额（万元）", "责任人", "进度状态", "备注"
])

// UI样式变量
const uiStyle = reactive({
  primaryColor: '#409EFF',
  secondaryColor: '#67C23A',
  warningColor: '#E6A23C',
  dangerColor: '#F56C6C',
  headerBgColor: 'linear-gradient(135deg, #f5f7fa 0%, #e4eaf5 100%)',
  cardShadow: '0 4px 12px rgba(0, 0, 0, 0.05)',
  hoverShadow: '0 6px 16px rgba(0, 0, 0, 0.08)'
})

// 2. 表格数据与本地存储（持久化所有修改/导入数据）
const tableData = ref([])
const hasStoredData = ref(false)
const STORAGE_KEY = 'purchaseProgressData'
const isLoading = ref(false) // 导入/导出加载状态
const loadingText = ref('处理中...')

// 初始数据模板（组织人用全称，显示时自动转简称）
const getInitialData = () => [
  ["", "中节能（甘肃）风力发电有限公司", "风电场2026年变电站及送出线路定检预试服务", "服务", "公开招标", "85.0", "万信", [], ""],
  ["", "中节能（肃北）风力发电有限公司", "昌西三风电场2026年度德能变频器安全性能提升技术改造服务", "服务", "委托询比", "62.0", "路文思", [], ""],
  ["", "青海东方华路新能源投资有限公司", "风电场2027-2029年风功率预测系统气象服务及系统维护技术服务框架（东润环能）", "服务", "询比采购", "48.0", "李兆铭", [], ""],
  ["", "中节能港建（甘肃）风力发电有限公司", "昌马特许权风场2026年-2028年风机导电轨弹性支撑及发电机组电缆更换服务框架合同", "服务", "直接采购", "95.0", "万信", [], ""],
  ["", "中节能（甘肃）风力发电有限公司", "昌马大坝风电场2026-2027年大重齿轮箱安全减震装置塔上检测及更换技术服务框架合同", "服务", "公开招标", "78.0", "路文思", [], ""]
]

// 加载本地数据（含导入数据）
const loadDataFromLocal = () => {
  const storedData = localStorage.getItem(STORAGE_KEY)
  if (storedData) {
    tableData.value = JSON.parse(storedData)
    hasStoredData.value = true
  } else {
    tableData.value = getInitialData()
    hasStoredData.value = false
  }
}

// 保存数据到本地（修改/导入后自动调用）
const saveDataToLocal = () => {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(tableData.value))
  hasStoredData.value = true
  const tip = document.querySelector('.storage-tip')
  if (tip) {
    tip.style.opacity = '1'
    setTimeout(() => tip.style.opacity = '0', 3000)
  }
}

// 3. Excel导入功能（支持.xlsx/.xls/.csv）
const handleExcelImport = (e) => {
  const file = e.target.files[0]
  if (!file) return

  // 验证文件格式
  const fileExt = file.name.split('.').pop().toLowerCase()
  if (!['xlsx', 'xls', 'csv'].includes(fileExt)) {
    alert('请上传Excel格式文件（.xlsx/.xls/.csv）')
    e.target.value = '' // 清空文件选择
    return
  }

  // 显示加载状态
  isLoading.value = true
  loadingText.value = 'Excel导入中...'

  const reader = new FileReader()
  reader.onload = (event) => {
    try {
      // 解析Excel文件
      const data = new Uint8Array(event.target.result)
      const workbook = XLSX.read(data, { type: 'array' })
      // 获取第一个工作表数据
      const firstSheetName = workbook.SheetNames[0]
      const worksheet = workbook.Sheets[firstSheetName]
      // 转为JSON（跳过表头，从第2行开始）
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, skipHeader: 1 })

      // 验证数据格式（需与表格列数匹配：9列基础数据+进度数组）
      const validData = jsonData.filter(row => row.length >= 9).map(row => {
        // 列映射：序号(0)→忽略，组织人(1)，项目名(2)，类型(3)，方式(4)，预算(5)，责任人(6)，备注(8)
        const orgFull = Object.keys(orgFullToShort).find(key => orgFullToShort[key].short === row[1]) || row[1]
        // 进度处理：第7列若为字符串（如“技术文件、采购文件”）则转为数组
        const progress = typeof row[7] === 'string' && row[7]
          ? row[7].split('、').map(step => ({ step, date: new Date().toISOString().split('T')[0] }))
          : []

        return [
          "", // 空列（与原数据结构对齐）
          orgFull, // 采购组织人（转为全称存储）
          row[2] || "", // 项目名称
          row[3] || "服务", // 采购类型（默认服务）
          row[4] || "公开招标", // 采购方式（默认公开招标）
          row[5] ? String(row[5]).replace('万元', '') : "0.0", // 预算（去除“万元”）
          row[6] || "万信", // 责任人（默认万信）
          progress, // 进度数组
          row[8] || "" // 备注
        ]
      })

      // 更新表格数据（合并现有数据+导入数据，避免覆盖）
      tableData.value = [...tableData.value, ...validData]
      saveDataToLocal() // 导入后自动保存
      alert(`Excel导入成功！共导入 ${validData.length} 条数据`)

    } catch (error) {
      console.error('Excel导入失败：', error)
      alert('Excel导入失败，请检查文件格式是否正确')
    } finally {
      // 关闭加载状态，清空文件选择
      isLoading.value = false
      e.target.value = ''
    }
  }

  // 读取文件（根据格式选择读取方式）
  if (fileExt === 'csv') {
    reader.readAsText(file, 'UTF-8') // CSV文件按文本读取
  } else {
    reader.readAsArrayBuffer(file) // Excel文件按二进制读取
  }
}

// 4. Excel导出功能（优化导出格式）
const exportToExcel = () => {
  isLoading.value = true
  loadingText.value = 'Excel导出中...'

  nextTick(() => {
    try {
      // 构建导出数据（表头+筛选后内容，显示简称）
      const excelData = [
        // 表头：序号、组织人（简称）、项目名、类型、方式、预算、责任人、进度、备注、操作
        ["序号", "采购组织人", "采购项目名称", "采购类型", "采购方式", "预算金额（万元）", "责任人", "进度状态", "备注", "操作"],
        ...filteredData.value.map((row, idx) => [
          idx + 1,
          orgFullToShort[row[1]]?.short || row[1], // 显示组织人简称
          row[2],
          row[3],
          row[4],
          `${row[5]} 万元`,
          row[6],
          row[7].map(item => item.step).join('、') || '未开始', // 进度用“、”分隔
          row[8] || '-',
          '删除' // 操作列占位
        ])
      ]

      // 生成Excel文件
      const worksheet = XLSX.utils.aoa_to_sheet(excelData)
      const workbook = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(workbook, worksheet, "采购进度表")
      // 下载文件（带日期）
      const date = new Date().toLocaleDateString().replace(/\//g, '-')
      XLSX.writeFile(workbook, `西北区域采购进度表_${date}.xlsx`)

    } catch (error) {
      console.error('Excel导出失败：', error)
      alert('Excel导出失败，请重试！')
    } finally {
      isLoading.value = false
    }
  })
}

// 5. 多条件筛选功能（适配简称筛选）
const filterForm = reactive({
  org: "",        // 筛选值为简称
  type: "",       // 采购类型
  method: "",     // 采购方式
  owner: "",      // 责任人
  progress: ""    // 进度状态
})

// 筛选后的数据（计算属性，处理组织人简称匹配）
const filteredData = computed(() => {
  return tableData.value.filter(row => {
    // 采购组织人筛选（简称匹配全称）
    if (filterForm.org) {
      const orgShort = orgFullToShort[row[1]]?.short || row[1]
      if (orgShort !== filterForm.org) return false
    }
    // 其他筛选条件
    if (filterForm.type && row[3] !== filterForm.type) return false
    if (filterForm.method && row[4] !== filterForm.method) return false
    if (filterForm.owner && row[6] !== filterForm.owner) return false
    if (filterForm.progress && !row[7].some(item => item.step === filterForm.progress)) return false
    return true
  })
})

// 执行筛选
const handleFilter = () => {
  initStatusChart()
}

// 重置筛选
const resetFilter = () => {
  filterForm.org = ""
  filterForm.type = ""
  filterForm.method = ""
  filterForm.owner = ""
  filterForm.progress = ""
  initStatusChart()
}

// 6. 编辑与进度相关功能（仅编辑权限可用）
const activeEdit = ref({ row: -1, col: -1, progressRow: -1, progressStep: '' })
const tempProgressDate = ref('')
const currentEditingProgress = ref({ row: -1, step: '' })
const tableRef = ref(null)
const hoverRowIndex = ref(-1)

// 列宽配置（缩小进度列宽度，适配低分辨率）
const columnWidths = ref([
  60,  // 序号（缩小）
  80,  // 采购组织人（简称占宽小）
  220, // 项目名称（适当缩小）
  90,  // 采购类型
  100, // 采购方式
  120, // 预算金额
  80,  // 责任人
  650, // 进度状态（核心缩小，适配低分辨率）
  120, // 备注
  80   // 操作
])

// 列宽拖动变量
const isResizing = ref(false)
const currentColIndex = ref(-1)
const startX = ref(0)
const startWidth = ref(0)

// 开始编辑单元格（仅编辑权限可调用）
const startEdit = (rowIndex, col) => {
  endEdit()
  activeEdit.value = { row: rowIndex, col, progressRow: -1, progressStep: '' }
  nextTick(() => {
    const input = document.getElementById(`input-${rowIndex}-${col}`)
    input && input.focus()
  })
}

// 结束编辑（自动保存）
const endEdit = () => {
  if (activeEdit.value.row !== -1 && editPermission.value) {
    saveDataToLocal()
  }
  activeEdit.value = { row: -1, col: -1, progressRow: -1, progressStep: '' }
}

// 开始编辑进度时间
const startProgressDateEdit = (rowIndex, step) => {
  const row = filteredData.value[rowIndex]
  const stepItem = row[7].find(item => item.step === step)
  if (stepItem) {
    tempProgressDate.value = stepItem.date
    currentEditingProgress.value = { 
      row: tableData.value.findIndex(item => item === row), 
      step 
    }
    activeEdit.value = { ...activeEdit.value, progressRow: rowIndex, progressStep: step }
  }
}

// 结束编辑进度时间
const endProgressDateEdit = () => {
  const { row: realIndex, step } = currentEditingProgress.value
  if (realIndex !== -1 && step && editPermission.value) {
    const stepItem = tableData.value[realIndex][7].find(item => item.step === step)
    if (stepItem) {
      stepItem.date = tempProgressDate.value
      tableData.value[realIndex] = [...tableData.value[realIndex]]
      saveDataToLocal()
    }
    currentEditingProgress.value = { row: -1, step: '' }
    activeEdit.value = { ...activeEdit.value, progressRow: -1, progressStep: '' }
  }
}

// 新增采购项目
const addNewRow = () => {
  const defaultOrg = Object.keys(orgFullToShort)[0] // 默认第一个组织人
  const newRow = [
    "", defaultOrg, "", "服务", 
    "公开招标", "0.0", "万信", [], ""
  ]
  tableData.value.push(newRow)
  nextTick(() => {
    const lastIdx = filteredData.value.length - 1
    startEdit(lastIdx, 2)
    saveDataToLocal()
  })
}

// 删除采购项目
const confirmDeleteRow = (rowIndex) => {
  const row = filteredData.value[rowIndex]
  const realIndex = tableData.value.findIndex(item => item === row)
  if (confirm("确定要删除这一行采购项目吗？此操作不可恢复！")) {
    tableData.value.splice(realIndex, 1)
    saveDataToLocal()
  }
}

// 切换进度状态
const toggleProgressStep = (rowIndex, step) => {
  const row = filteredData.value[rowIndex]
  const realIndex = tableData.value.findIndex(item => item === row)
  const currentProgress = row[7]
  const stepExists = currentProgress.some(item => item.step === step)
  
  if (stepExists) {
    row[7] = currentProgress.filter(item => item.step !== step)
  } else {
    const today = new Date().toISOString().split('T')[0]
    currentProgress.push({ step, date: today })
    currentProgress.sort((a, b) => progressSteps.value.indexOf(a.step) - progressSteps.value.indexOf(b.step))
    row[7] = [...currentProgress]
  }
  tableData.value[realIndex] = [...row]
  saveDataToLocal()
  initStatusChart()
}

// 检查进度超期
const checkOverdue = (progressArray, stepIndex) => {
  if (stepIndex === 0) return false
  const currentStep = progressSteps.value[stepIndex]
  const prevStep = progressSteps.value[stepIndex - 1]
  const currentItem = progressArray.find(item => item.step === currentStep)
  const prevItem = progressArray.find(item => item.step === prevStep)
  
  if (!currentItem || !prevItem) return false
  const currentDate = new Date(currentItem.date)
  const prevDate = new Date(prevItem.date)
  const daysDiff = (currentDate - prevDate) / (1000 * 60 * 60 * 24)
  return daysDiff > 7
}

const checkLineOverdue = (progressArray, stepIndex) => {
  return checkOverdue(progressArray, stepIndex + 1)
}

// 7. 列宽拖动功能（仅编辑权限可用）
const startResize = (e, index) => {
  if (!editPermission.value) return
  isResizing.value = true
  currentColIndex.value = index
  startX.value = e.clientX
  const th = tableRef.value.querySelectorAll('th')[index]
  startWidth.value = th.offsetWidth
  document.body.style.cursor = 'col-resize'
  document.addEventListener('mousemove', handleResize)
  document.addEventListener('mouseup', stopResize)
}

const handleResize = (e) => {
  if (!isResizing.value) return
  const widthDiff = e.clientX - startX.value
  const newWidth = startWidth.value + widthDiff
  if (newWidth >= 60) { // 最小宽度限制从80改为60，更适配低分辨率
    columnWidths.value[currentColIndex.value] = newWidth
  }
}

const stopResize = () => {
  isResizing.value = false
  currentColIndex.value = -1
  document.body.style.cursor = ''
  document.removeEventListener('mousemove', handleResize)
  document.removeEventListener('mouseup', stopResize)
}

// 8. 工具方法
const formatDate = (dateStr) => {
  if (!dateStr) return ''
  const date = new Date(dateStr)
  const month = date.getMonth() + 1
  const day = date.getDate()
  return `${month}/${day}`
}

// 9. 图表初始化
const statusChart = ref(null)
let myStatusChart = null

const initStatusChart = () => {
  if (!statusChart.value) return
  myStatusChart = echarts.init(statusChart.value)
  const getChartData = () => {
    const stepCount = {}
    progressSteps.value.forEach(step => stepCount[step] = 0)
    filteredData.value.forEach(row => {
      row[7].forEach(item => stepCount[item.step]++)
    })
    return {
      xData: progressSteps.value,
      yData: Object.values(stepCount)
    }
  }
  const chartData = getChartData()
  const option = {
    tooltip: { 
      trigger: 'axis', 
      axisPointer: { type: 'shadow' },
      backgroundColor: 'rgba(255, 255, 255, 0.9)',
      borderColor: uiStyle.primaryColor,
      borderWidth: 1,
      textStyle: { color: '#333' }
    },
    grid: { left: '3%', right: '4%', bottom: '20%', top: '15%', containLabel: true },
    xAxis: [{
      type: 'category',
      data: chartData.xData,
      axisLabel: { interval: 0, rotate: 45, fontSize: 11, color: '#666', textAlign: 'center' }, // 字体缩小+旋转角度
      axisLine: { lineStyle: { color: '#e5e7eb' } }
    }],
    yAxis: [{
      type: 'value',
      name: '项目数量（个）',
      nameTextStyle: { color: '#666', fontSize: 11, textAlign: 'center' },
      min: 0,
      interval: 1,
      axisLabel: { formatter: '{value}', fontSize: 11, color: '#666', textAlign: 'center' },
      axisLine: { lineStyle: { color: '#e5e7eb' } },
      splitLine: { lineStyle: { color: '#f5f7fa' } }
    }],
    series: [{
      name: '项目数量',
      type: 'bar',
      barWidth: '60%', // 增加柱状图宽度，减少横向占宽
      data: chartData.yData,
      label: {
        show: true,
        position: 'top',
        fontSize: 11,
        color: '#333',
        textAlign: 'center'
      },
      itemStyle: {
        color: (params) => {
          const colorList = [
            uiStyle.primaryColor, uiStyle.secondaryColor, uiStyle.warningColor,
            uiStyle.dangerColor, '#909399', '#C084FC', '#13C2C2',
            '#FF7A45', '#FFC53D', '#722ED1', '#0FC6C2'
          ]
          return colorList[params.dataIndex % colorList.length]
        },
        borderRadius: 3
      }
    }]
  }
  myStatusChart.setOption(option)
  window.addEventListener('resize', () => myStatusChart.resize())
}

// 10. 生命周期
onMounted(() => {
  initPermission() // 初始化权限
  loadDataFromLocal() // 加载本地数据
  nextTick(() => {
    initStatusChart()
    // 监听筛选数据变化
    watch(filteredData, () => {
      initStatusChart()
    }, { deep: true })
  })
})

onUnmounted(() => {
  document.removeEventListener('mousemove', handleResize)
  document.removeEventListener('mouseup', stopResize)
  if (myStatusChart) {
    window.removeEventListener('resize', () => myStatusChart.resize())
  }
})
</script>

<style scoped>
/* 1. 全局容器 */
.app-container {
  width: 99%; /* 宽度改为99%，减少边距 */
  max-width: 1920px;
  margin: 10px auto; /* 减少上下边距 */
  font-family: 'PingFang SC', 'Microsoft YaHei', sans-serif;
  font-size: 12px; /* 全局字体缩小1px，适配低分辨率 */
  color: #374151;
  background-color: #f9fafb;
  padding: 15px;
  box-sizing: border-box;
  border-radius: 8px;
}

/* 2. 标题区 */
.page-header {
  text-align: center;
  margin-bottom: 15px;
}
.page-header h2 {
  font-size: 18px;
  color: #2c3e50;
  margin-bottom: 5px;
  font-weight: 600;
}
.header-desc {
  font-size: 11px;
  color: #909399;
  margin: 0;
}

/* 3. 操作区（筛选+按钮） */
.operation-card {
  background-color: white;
  border-radius: 6px;
  padding: 12px 15px;
  margin-bottom: 15px;
  box-shadow: v-bind('uiStyle.cardShadow');
  transition: box-shadow 0.3s;
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.operation-card:hover {
  box-shadow: v-bind('uiStyle.hoverShadow');
}

/* 筛选组（缩小间距） */
.filter-group {
  display: flex;
  flex-wrap: wrap;
  gap: 8px 12px; /* 缩小横向和纵向间距 */
  align-items: center;
}
.filter-item {
  display: flex;
  align-items: center;
  gap: 6px;
}
.filter-item label {
  font-size: 11px;
  color: #666;
  white-space: nowrap;
}
.filter-select {
  padding: 5px 10px; /* 缩小内边距 */
  border: 1px solid #d1d5db;
  border-radius: 4px;
  outline: none;
  font-size: 11px;
  background-color: white;
  cursor: pointer;
  min-width: 110px; /* 缩小最小宽度 */
  appearance: none;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10' viewBox='0 0 24 24' fill='none' stroke='%23666' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpolyline points='6 9 12 15 18 9'%3E%3C/polyline%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 6px center;
  padding-right: 22px;
}
.filter-select:disabled {
  background-color: #f9fafb;
  cursor: not-allowed;
}
.reset-filter-btn {
  padding: 5px 10px;
  background-color: white;
  color: #666;
  border: 1px solid #d1d5db;
  border-radius: 4px;
  cursor: pointer;
  font-size: 11px;
  transition: background-color 0.2s;
  margin-left: auto;
}
.reset-filter-btn:disabled {
  background-color: #f9fafb;
  cursor: not-allowed;
}
.reset-filter-btn:hover:not(:disabled) {
  background-color: #f9fafb;
}

/* 按钮组（缩小按钮尺寸） */
.btn-group {
  display: flex;
  gap: 8px;
  align-items: center;
}
/* 导入按钮（隐藏原生input，用label包裹） */
.import-btn {
  display: flex;
  align-items: center;
  gap: 5px;
  padding: 6px 12px;
  background-color: #13C2C2;
  color: white;
  border: none;
  border-radius: 4px;
  cursor: pointer;
  font-size: 12px;
  transition: background-color 0.2s;
}
.import-btn:hover {
  background-color: #0fb8b8;
}
.excel-file-input {
  display: none; /* 隐藏原生文件输入框 */
}
.label-btn {
  display: inline-flex;
  align-items: center;
}
.export-btn {
  display: flex;
  align-items: center;
  gap: 5px;
  padding: 6px 12px;
  background-color: #67C23A;
  color: white;
  border: none;
  border-radius: 4px;
  cursor: pointer;
  font-size: 12px;
  transition: background-color 0.2s;
}
.export-btn:hover {
  background-color: #52c41a;
}
.add-row-btn {
  display: flex;
  align-items: center;
  gap: 5px;
  padding: 6px 12px;
  background-color: v-bind('uiStyle.primaryColor');
  color: white;
  border: none;
  border-radius: 4px;
  cursor: pointer;
  font-size: 12px;
  transition: background-color 0.2s;
}
.add-row-btn:hover {
  background-color: #337ab7;
}
.icon-import, .icon-export, .icon-add, .icon-delete, .icon-save {
  font-style: normal;
  font-size: 11px;
}

/* 4. 表格区 */
.table-card {
  background-color: white;
  border-radius: 6px;
  margin-bottom: 15px;
  box-shadow: v-bind('uiStyle.cardShadow');
  overflow: hidden;
  transition: box-shadow 0.3s;
}
.table-card:hover {
  box-shadow: v-bind('uiStyle.hoverShadow');
}

/* 表格统计 */
.table-stats {
  padding: 8px 15px;
  border-bottom: 1px solid #f3f4f6;
  font-size: 11px;
  color: #666;
  display: flex;
  align-items: center;
  gap: 8px;
}
.table-stats strong {
  color: #333;
  font-size: 12px;
}
.reset-link {
  color: v-bind('uiStyle.primaryColor');
  text-decoration: none;
}
.reset-link:hover {
  text-decoration: underline;
}

/* 表格滚动容器 */
.table-scroll-container {
  overflow-x: auto;
  /* 低分辨率下强制隐藏横向滚动条（可选，根据需求调整） */
  /* -ms-overflow-style: none;
  scrollbar-width: none; */
}
/* .table-scroll-container::-webkit-scrollbar {
  display: none;
} */
.editable-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 11px;
  table-layout: fixed;
}
.editable-table th {
  padding: 8px 4px; /* 缩小表头内边距 */
  font-weight: 600;
  color: #374151;
  position: sticky;
  top: 0;
  z-index: 10;
  user-select: none;
  border-bottom: 2px solid #e5e7eb;
}
.editable-table td {
  padding: 6px 4px; /* 缩小单元格内边距 */
  border-bottom: 1px solid #f3f4f6;
  transition: background-color 0.2s;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
/* 行hover */
.table-row.row-hover td {
  background-color: #f8fafc;
}
/* 序号列 */
.serial-number {
  font-weight: 500;
  color: #666;
  background-color: #fefeff;
  position: sticky;
  left: 0;
  z-index: 5;
  border-right: 1px solid #e5e7eb;
}
/* 无数据提示 */
.no-data {
  height: 80px;
  line-height: 80px;
  color: #909399;
  font-size: 12px;
  background-color: #f9fafb;
}

/* 5. 列宽拖动 */
.resizable-header {
  position: relative;
  padding-right: 12px; /* 缩小拖动区宽度 */
}
.resize-handle {
  position: absolute;
  right: 0;
  top: 0;
  width: 4px; /* 缩小拖动手柄宽度 */
  height: 100%;
  cursor: col-resize;
  background-color: transparent;
}
.resize-handle:hover {
  background-color: v-bind('uiStyle.primaryColor');
  opacity: 0.6;
}

/* 6. 输入框与下拉框（缩小尺寸） */
.edit-input {
  width: 85%; /* 缩小输入框宽度 */
  padding: 4px 6px; /* 缩小内边距 */
  border: 1px solid #d1d5db;
  border-radius: 3px;
  outline: none;
  font-size: 11px;
  box-sizing: border-box;
  transition: border-color 0.2s, box-shadow 0.2s;
}
.edit-input:focus {
  border-color: v-bind('uiStyle.primaryColor');
  box-shadow: 0 0 0 2px rgba(64, 158, 255, 0.1);
}
.project-name-input {
  width: 90%;
}
.project-name-span {
  display: inline-block;
  width: 90%;
  white-space: normal;
  word-break: break-all;
  font-size: 11px;
  line-height: 1.3;
}
.select-input {
  width: 90%; /* 缩小下拉框宽度 */
  padding: 4px 6px; /* 缩小内边距 */
  border: 1px solid #d1d5db;
  border-radius: 3px;
  outline: none;
  font-size: 11px;
  background-color: white;
  cursor: pointer;
  transition: border-color 0.2s, box-shadow 0.2s;
  appearance: none;
  background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10' viewBox='0 0 24 24' fill='none' stroke='%23666' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpolyline points='6 9 12 15 18 9'%3E%3C/polyline%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: right 6px center;
  padding-right: 20px;
}
.select-input:disabled {
  background-color: #f9fafb;
  cursor: not-allowed;
}
.select-input:focus:not(:disabled) {
  border-color: v-bind('uiStyle.primaryColor');
  box-shadow: 0 0 0 2px rgba(64, 158, 255, 0.1);
}

/* 7. 进度状态（核心优化：缩小间隔） */
.progress-td {
  padding: 6px 2px; /* 缩小内边距 */
  overflow: visible;
}
.progress-bar-container {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  width: 100%;
  gap: 2px; /* 增加容器内间距，替代步骤内边距 */
}
.progress-step {
  display: flex;
  flex-direction: column;
  align-items: center;
  flex: 1;
  position: relative;
  padding: 0 1px; /* 大幅缩小步骤内边距（原3px→1px） */
}
/* 缩小进度圆点 */
.step-dot {
  width: 14px; /* 原18px→14px */
  height: 14px; /* 原18px→14px */
  border-radius: 50%;
  background-color: #d1d5db;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 9px; /* 原11px→9px */
  color: white;
  z-index: 2;
  transition: background-color 0.2s, box-shadow 0.2s;
}
.progress-step.completed .step-dot {
  background-color: v-bind('uiStyle.primaryColor');
  box-shadow: 0 0 0 1.5px rgba(64, 158, 255, 0.2); /* 缩小阴影 */
}
.progress-step.overdue .step-dot {
  background-color: v-bind('uiStyle.warningColor');
  box-shadow: 0 0 0 1.5px rgba(230, 162, 60, 0.3); /* 缩小阴影 */
}
/* 调整连接线位置 */
.step-line {
  position: absolute;
  top: 7px; /* 原9px→7px，匹配小圆点 */
  left: 50%;
  width: 100%;
  height: 1.2px; /* 原1.5px→1.2px，变细 */
  background-color: #d1d5db;
  z-index: 1;
  transition: background-color 0.2s;
}
.step-line.line-overdue {
  background-color: v-bind('uiStyle.warningColor');
  height: 1.5px; /* 原2px→1.5px */
}
/* 缩小进度名称字体与间距 */
.step-label {
  margin-top: 3px; /* 原5px→3px */
  font-size: 9px; /* 原11px→9px，核心缩小 */
  color: #666;
  white-space: nowrap;
  z-index: 2;
}
/* 缩小进度时间字体与间距 */
.step-date {
  margin-top: 2px; /* 原3px→2px */
  font-size: 8px; /* 原10px→8px，核心缩小 */
  color: #999;
  z-index: 2;
}
.date-input-small {
  width: 60px; /* 原70px→60px */
  padding: 3px 4px; /* 原4px→3px */
  border: 1px solid #d1d5db;
  border-radius: 3px;
  outline: none;
  font-size: 8px; /* 原10px→8px */
  color: #333;
  cursor: pointer;
  transition: border-color 0.2s;
}
.date-input-small:focus {
  border-color: v-bind('uiStyle.primaryColor');
}

/* 8. 删除按钮（缩小尺寸） */
.delete-btn {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 3px;
  padding: 3px 6px; /* 原4px→3px */
  background-color: #fef2f2;
  color: v-bind('uiStyle.dangerColor');
  border: 1px solid #fecdd3;
  border-radius: 3px;
  cursor: pointer;
  font-size: 11px; /* 原12px→11px */
  transition: background-color 0.2s;
}
.delete-btn:hover {
  background-color: #fee2e2;
}

/* 9. 图表区（缩小尺寸，适配低分辨率） */
.chart-card {
  background-color: white;
  border-radius: 6px;
  padding: 15px;
  margin-bottom: 15px;
  box-shadow: v-bind('uiStyle.cardShadow');
  transition: box-shadow 0.3s;
}
.chart-card:hover {
  box-shadow: v-bind('uiStyle.hoverShadow');
}
.chart-title {
  font-size: 13px; /* 原14px→13px */
  color: #374151;
  margin-top: 0;
  margin-bottom: 10px; /* 原15px→10px */
  font-weight: 600;
  border-left: 3px solid v-bind('uiStyle.primaryColor');
  padding-left: 8px; /* 原10px→8px */
}
.chart-container {
  width: 100%;
  height: 300px; /* 原380px→300px，大幅缩小高度 */
  border-radius: 4px;
  background-color: #f9fafb;
  padding: 10px; /* 原15px→10px */
  box-sizing: border-box;
}

/* 10. 提示与加载模态框 */
.storage-tip {
  position: fixed;
  bottom: 15px;
  right: 15px;
  background-color: rgba(64, 158, 255, 0.9);
  color: white;
  padding: 8px 12px; /* 原10px→8px */
  border-radius: 4px;
  font-size: 11px; /* 原12px→11px */
  display: flex;
  align-items: center;
  gap: 5px;
  box-shadow: 0 3px 8px rgba(64, 158, 255, 0.3);
  opacity: 0;
  transition: opacity 0.3s;
  z-index: 100;
}

/* 加载模态框（居中显示） */
.loading-modal {
  position: fixed;
  top: 0;
  left: 0;
  width: 100%;
  height: 100%;
  background-color: rgba(255, 255, 255, 0.85);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 999;
}
.loading-content {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 10px;
  background-color: white;
  padding: 20px 30px;
  border-radius: 8px;
  box-shadow: 0 4px 16px rgba(0, 0, 0, 0.1);
}
.loading-spinner {
  width: 30px; /* 原40px→30px */
  height: 30px; /* 原40px→30px */
  border: 3px solid #f3f3f3;
  border-top: 3px solid v-bind('uiStyle.primaryColor');
  border-radius: 50%;
  animation: spin 1s linear infinite;
}
@keyframes spin {
  0% { transform: rotate(0deg); }
  100% { transform: rotate(360deg); }
}
.loading-content p {
  font-size: 13px;
  color: #333;
  margin: 0;
}

/* 11. 响应式适配（强化低分辨率支持） */
@media (max-width: 1200px) { /* 降低响应式触发阈值 */
  .editable-table th {
    padding: 6px 3px;
    font-size: 10px;
  }
  .editable-table td {
    padding: 5px 3px;
    font-size: 10px;
  }
  .chart-container {
    height: 250px;
  }
  .columnWidths {
    [7]: 550; /* 进度列进一步缩小 */
  }
  .filter-group {
    gap: 6px 8px;
  }
  .filter-select {
    min-width: 90px;
  }
  .btn-group {
    flex-wrap: wrap; /* 按钮组换行 */
  }
}
@media (max-width: 768px) {
  .app-container {
    padding: 8px;
  }
  .operation-card {
    padding: 8px 10px;
  }
  .filter-group {
    flex-direction: column;
    align-items: stretch;
  }
  .filter-item {
    width: 100%;
    justify-content: space-between;
  }
  .filter-select {
    width: 100%;
    min-width: auto;
  }
  .reset-filter-btn {
    margin-left: 0;
    width: 100%;
  }
  .btn-group {
    flex-direction: column;
    align-items: stretch;
  }
  .import-btn, .export-btn, .add-row-btn {
    width: 100%;
    justify-content: center;
  }
  .chart-container {
    height: 200px;
  }
  .columnWidths {
    [7]: 400; /* 进度列最小宽度 */
  }
  .page-header h2 {
    font-size: 16px;
  }
  .table-stats {
    flex-direction: column;
    align-items: flex-start;
    gap: 4px;
    padding: 8px 10px;
  }
  /* 进度步骤标签隐藏（极端小屏幕） */
  .step-label {
    display: none;
  }
}
</style>
