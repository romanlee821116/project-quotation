<template>
  <div class="excel-reader">
    <div v-if="loading">
      讀取中...
    </div>
    
    <div v-if="error" class="error">
      <p>錯誤：{{ error }}</p>
    </div>
    
    <div v-if="!loading && xlsxData" class="data-display">
      <h1>工程估價單</h1>
      <button class="reset-btn" @click="reset">重置</button>
      <div
        v-for="(block, index) in blockList"
        :key="block.id"
        class="block"
      >
        <template v-if="block.id !== 'lighting'">
          <div class="block-name">
            {{ `${index + 1}. ${block.name}` }}
            <div
              v-if="block.desc"
              class="block-desc"
            >
              {{ block.desc }}
            </div>
          </div>
          <div class="block-data">
            <div
              v-for="item in block.item"
              :key="item.itemId"
              class="item"
            >
              <div class="sub-item">
                <input
                  type="checkbox"
                  :checked="isSelected(item.itemId)"
                  @change="checkItem(item)"
                >
                {{ item.itemName }}
              </div>
              <div>
                <div class="sub-item-group">
                  <input
                    type="text"
                    :value="item.qty"
                    @change="updateItemQty(item.itemId, $event.target.value, 'commonData')"
                  >
                  {{ item.unit }}
                  <div
                    v-if="item.extraColumnType"
                    class="sub-item"
                  >
                    <input
                      :type="item.extraColumnType"
                      :value="item.columnValue"
                      @change="updateItemQty(item.itemId, $event.target.value, 'commonData', true)"
                    >
                    {{ item.columnDesc }}
                  </div>
                  <div class="sub-item">
                    <input
                      type="text"
                      :value="item.price"
                      @change="updateItemPrice(item.itemId, $event.target.value, 'commonData')"
                    >
                    元
                  </div>
                </div>
                <div
                  v-if="item.qty > 0 && isSelected(item.itemId)"
                  class="sub-item sub-total"
                >
                  共計：{{ item.price * item.qty }} 元
                </div>
              </div>
            </div>
          </div>
        </template>


        <!-- 燈具採購：特規 -->
        <div v-else class="light-block">
          <div class="block-name">
            {{ `${index + 1}. ${block.name}` }}
            <div class="light-type-btn">
              <button
                :class="['diffuser-btn', isDiffuserOn ? 'active' : '']"
                @click="isDiffuserOn = !isDiffuserOn"
              >
                散光片：{{ isDiffuserOn ? '開' : '關' }}
              </button>
              <select v-model="selectedLightType">
                <option
                  v-for="lightType in lightTypeList"
                  :key="lightType"
                  :value="lightType"
                >
                  {{ lightType }}
                </option>
              </select>
            </div>
          </div>
          <div class="block-data">
            <div
              v-for="item in filterLightingData"
              :key="item.itemId"
              class="item"
            >
              <div class="sub-item">
                <input
                  type="checkbox"
                  :checked="isSelected(item.itemId)"
                  @change="checkItem(item)"
                >
                {{ item.itemName }}
              </div>
              <div class="sub-item-group">
                <div class="sub-item">
                  型號
                  <input
                    type="text"
                    :value="item.itemType"
                  >
                </div>
                <div class="sub-item">
                  <input
                    type="text"
                    :value="item.qty"
                    @change="updateItemQty(item.itemId, $event.target.value, 'lightingData')"
                  >
                  {{ item.unit }}
                </div>
                <div class="sub-item">
                  <input
                    type="text"
                    :value="item.price"
                    @change="updateItemPrice(item.itemId, $event.target.value, 'lightingData')"
                  >
                  元
                </div>
              </div>
              <div
                v-if="item.qty > 0 && isSelected(item.itemId)"
                class="sub-item sub-total"
              >
                共計：{{ item.price * item.qty }} 元
              </div>
            </div>
          </div>
        </div>

      </div>
      <!-- 估價估價單 -->
      <div class="block total">
        <div class="block-name">
          估價單
          <button
            v-if="sumTotalList.length > 0"
            @click="showPreviewModal"
          >
            預覽估價單
          </button>
        </div>
        <template v-if="sumTotalList.length > 0">
          <div
            v-for="section in sumTotalList"
            :key="section.id"
            class="section"
          >
            <div class="section-name">
              {{ section.name }}
            </div>
            <div class="section-data">
              <table>
                <thead>
                  <tr>
                    <th>項目</th>
                    <th>數量</th>
                    <th>單位</th>
                    <th>單價</th>
                    <th>小計</th>
                  </tr>
                </thead>
                <tbody>
                  <tr v-for="item in section.sectionItemList" :key="item.itemId">
                    <td>{{ item.itemName }}</td>
                    <td>{{ item.qty }}</td>
                    <td>{{ item.unit }}</td>
                    <td>{{ item.price }}</td>
                    <td>{{ item.price * item.qty }}</td>
                  </tr>
                  <tr class="section-total">
                    <td colspan="4">合計</td>
                    <td>{{ section.total }}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div class="quotation-total">
            總計:
            <b>
              {{ sumTotalList.reduce((acc, section) => acc + section.total, 0) }}
            </b>
            元
          </div>
        </template>
        <template v-else>
          <div class="no-data">
            尚未選取任何資料
          </div>
        </template>
      </div>
    </div>

    <!-- 預覽彈窗 -->
    <QuotationPreviewModal
      :show="showModal"
      :quotation-data="sumTotalList"
      :current-date="currentDate"
      @close="closeModal"
      @export="handleExportComplete"
    />
  </div>
</template>

<script setup>
import { ref, computed, reactive, watch } from 'vue'
import * as XLSX from 'xlsx'
import _ from 'lodash'
import { onMounted } from 'vue'
import { sectionConfig } from '../config/sectionConfig'
import QuotationPreviewModal from './QuotationPreviewModal.vue'

const validNumberRegex = /^(0|[1-9]\d*)$/

const selectedItemList = ref([])
const loading = ref(false)
const error = ref('')
const originalXlsxData = reactive({
  commonData: [],
  lightingData: [],
})
const xlsxData = reactive({
  commonData: [],
  lightingData: [],
})
const selectedLightType = ref('')
const isDiffuserOn = ref(false)
const lightTypeList = ref([])
const showModal = ref(false)
const currentDate = ref('')

watch([selectedLightType, isDiffuserOn], () => {
  selectedItemList.value = selectedItemList.value.filter(item => item.blockId !== 'lighting')
}, {
  immediate: false
})

const blockList = computed(() => {
  return sectionConfig.map(section => ({
    id: section.id,
    name: section.name,
    desc: section.desc,
    item: xlsxData.commonData.filter(item => item.blockId === section.id),
  }))
})

const filterLightingData = computed(() => {
  return xlsxData.lightingData.filter(item => item.lightType === selectedLightType.value && item.isDiffuser === isDiffuserOn.value)
})

const sumTotalList = computed(() => {
  const data = sectionConfig.map(section => {
    section.sectionItemList = selectedItemList.value.filter(item => item.blockId === section.id)
    section.total = section.sectionItemList.reduce((acc, item) => acc + item.price * item.qty, 0)
    return section
  }).filter(section => section.total > 0)
  return data
})

const reset = () => {
  selectedItemList.value = []
  xlsxData.commonData = _.cloneDeep(originalXlsxData.commonData)
  xlsxData.lightingData = _.cloneDeep(originalXlsxData.lightingData)
  selectedLightType.value = lightTypeList.value[0]
  isDiffuserOn.value = false
}

const isSelected = (itemId) => {
  return selectedItemList.value.some(obj => obj.itemId === itemId)
}

const checkItem = (item) => {
  if (isSelected(item.itemId)) {
    selectedItemList.value = selectedItemList.value.filter(obj => obj.itemId !== item.itemId)
  } else {
    selectedItemList.value.push(item)
  }
}

const updateItemQty = (itemId, qty, dataKey, isExtraColumn = false) => {
  if (!validNumberRegex.test(qty)) {
    return;
  }
  if (isExtraColumn) {
    xlsxData[dataKey].find(item => item.itemId === itemId).columnValue = qty
    return;
  }
  xlsxData[dataKey].find(item => item.itemId === itemId).qty = qty
}

const updateItemPrice = (itemId, price, dataKey) => {
  if (!validNumberRegex.test(price)) {
    return;
  }
  xlsxData[dataKey].find(item => item.itemId === itemId).price = price
}

// 處理字串轉陣列的函數
const processStringToArray = (value) => {
  // 如果是字串且包含逗號，則分割
  if (typeof value === 'string' && value.includes(',')) {
    return value.split(',').map(item => item.trim())
  }
  // 如果是單一值（如 "240" 或 "Panasonic 星光"），轉為陣列
  if (typeof value === 'string') {
    return [value.trim()]
  }
  return []
}

const readExcelFile = async () => {
  loading.value = true
  error.value = ''
  xlsxData.commonData = []
  xlsxData.lightingData = []
  
  try {
    // 讀取 Excel 檔案
    const response = await fetch('/project_quotation.xlsx')
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`)
    }
    
    const arrayBuffer = await response.arrayBuffer()
    
    // 使用 xlsx 解析檔案
    const workbook = XLSX.read(arrayBuffer, { type: 'array' })
    
    const firstSheetName = workbook.SheetNames[0]
    const secondSheetName = workbook.SheetNames[1]
    const worksheet = workbook.Sheets[firstSheetName]
    const secondSheet = workbook.Sheets[secondSheetName]
    const firstSheetResult = XLSX.utils.sheet_to_json(worksheet, { 
      header: ['blockId',	'itemId',	'itemName', 'itemDesc',	'unit',	'qty',	'price',	'extraColumnType',	'columnValue',	'columnDesc'],
      defval: null,
      range: 1
    })

    const secondSheetResult = XLSX.utils.sheet_to_json(secondSheet, { 
      header: ['blockId', 'itemId',	'itemName',	'lightType',	'itemType',	'isDiffuser',	'itemDesc',	'unit',	'qty',	'price'],
      defval: null,
      range: 1
    })

    // 處理 columnOptions 和 columnOptionPrice，將字串轉換為陣列
    const processedFirstSheetResult = firstSheetResult.map(item => ({
      ...item,
      columnOptions: processStringToArray(item.columnOptions),
      columnOptionPrice: processStringToArray(item.columnOptionPrice)
    }))

    xlsxData.commonData = processedFirstSheetResult
    xlsxData.lightingData = secondSheetResult
    originalXlsxData.commonData = _.cloneDeep(xlsxData.commonData)
    originalXlsxData.lightingData = _.cloneDeep(xlsxData.lightingData)

    lightTypeList.value = [...new Set(secondSheetResult.map(item => item.lightType))]
    selectedLightType.value = lightTypeList.value[0]
    
  } catch (err) {
    error.value = err.message
    console.error('讀取 Excel 檔案時發生錯誤：', err)
  } finally {
    loading.value = false
  }
}

const showPreviewModal = () => {
  currentDate.value = new Date().toLocaleDateString('zh-TW')
  showModal.value = true
}

const closeModal = () => {
  showModal.value = false
}

const handleExportComplete = () => {
  // 匯出完成後的處理
  closeModal()
}

onMounted(() => {
  readExcelFile()
})
</script>

<style scoped lang="scss">

$border-color: #e5e7eb;
.data-display {
  padding: 20px;
  position: relative;

  h1 {
    font-size: 24px;
    text-align: center;
  }

  button {
    height: 40px;
    padding: 8px 12px;
    border: 1px solid $border-color;
    border-radius: 4px;
    cursor: pointer;
    background-color: white;
    transition: background-color 0.3s ease;

    &:hover {
      background-color: #f9fafb;
    }
  }

  .reset-btn {
    position: absolute;
    padding: 8px 20px;
    right: 20px;
    top: 40px;
  }

  .block {
    border: 1px solid $border-color;
    border-radius: 8px;
    margin-bottom: 20px;

    .block-name {
      font-size: 18px;
      padding: 20px;
      border-bottom: 1px solid $border-color;

      .block-desc {
        font-size: 14px;
        color: #8b8f94;
      }
    }

    .block-data {
      padding: 0 20px;

      .item {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 24px 0;
        border-bottom: 1px solid $border-color;
        position: relative;

        &:last-child {
          border-bottom: none;
        }

        input {
          padding: 8px 12px;
          border: 1px solid $border-color;
          border-radius: 4px;
          margin: 0 8px;
          text-align: right;
        }

        input[type="checkbox"] {
          height: 16px;
          width: 16px;
          cursor: pointer;
        }

        .sub-item-group {
          display: flex;
          align-items: center;
          justify-content: space-between;
          margin-left: 12px;
        }

        .sub-item {
          display: flex;
          align-items: center;

          &.sub-total {
            position: absolute;
            right: 0;
            bottom: 0;
            font-size: 14px;
            color: blue;
          }
        }
      }
    }
  }

  .light-block {
    .block-name {
      display: flex;
      align-items: center;
      justify-content: space-between;
    }

    .light-type-btn {
      button, select {
        height: 40px;
        padding: 8px 12px;
        border: 1px solid $border-color;
        border-radius: 4px;
        margin-left: 12px;
        cursor: pointer;
      }

      .diffuser-btn.active {
        background-color: rgba(240, 253, 244, 1);
        border-color: rgba(167, 230, 213, 1);
      }
    }
  }

  .block.total {
    .block-name {
      display: flex;
      align-items: center;
      justify-content: space-between;
    }

    .section {
      padding: 24px;
      font-size: 14px;

      .section-name {
        font-size: 18px;
        font-weight: bold;
        margin-bottom: 12px;
      }

      .section-data table {
        border-collapse: separate;
        border-spacing: 0;
        border-radius: 8px;
        overflow: hidden;
        border: 1px solid $border-color;
        width: 100%;
        table-layout: fixed;

        th {
          background-color: #f9fafb;
          text-align: right;
          padding: 8px 12px;

          &:first-child {
            text-align: left;
            width: 40%; /* 項目名稱 */
          }

          &:nth-child(2) {
            width: 10%; /* 數量 */
          }

          &:nth-child(3) {
            width: 10%; /* 單位 */
          }

          &:nth-child(4) {
            width: 20%; /* 單價 */
          }

          &:nth-child(5) {
            width: 20%; /* 小計 */
          }
        }

        tr {
          border-bottom: 1px solid $border-color;

          &:last-child {
            border-bottom: none;
          }

          &.section-total {
            background-color: #f9fafb;
          }
        }

        td {
          text-align: right;
          padding: 8px 12px;

          &:first-child {
            text-align: left;
          }
        }
      }
    }

    .quotation-total {
      font-size: 18px;
      padding: 0  24px 24px;
      text-align: right;

      b {
        color: blue;
      }
    }

    .no-data {
      padding: 48px 0;
      text-align: center;
      color: #8b8f94;
    }
  }
}
</style>
