<template>
  <div v-if="show" class="modal-overlay" @click="closeModal">
    <div class="modal-content" @click.stop>
      <div class="modal-header">
        <h2>估價單預覽</h2>
        <button class="close-btn" @click="closeModal">×</button>
      </div>
      <div class="modal-body">
        <div class="preview-content">
          <div class="quotation-header">
            <h1>工程估價單</h1>
            <p>日期：{{ currentDate }}</p>
          </div>
          
          <div v-for="section in quotationData" :key="section.id" class="preview-section">
            <h3>{{ section.name }}</h3>
            <table class="preview-table">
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
                <tr class="section-total-row">
                  <td colspan="4">合計</td>
                  <td>{{ section.total }}</td>
                </tr>
              </tbody>
            </table>
          </div>
          
          <div class="preview-total">
            <h2>總計：{{ grandTotal }} 元</h2>
          </div>
        </div>
      </div>
      <div class="modal-footer">
        <button class="export-btn" @click="handleExport">匯出 Excel</button>
      </div>
    </div>
  </div>
</template>

<script setup>
import { computed } from 'vue'
import * as XLSX from 'xlsx'

const props = defineProps({
  show: {
    type: Boolean,
    default: false
  },
  quotationData: {
    type: Array,
    default: () => []
  },
  currentDate: {
    type: String,
    default: ''
  }
})

const emit = defineEmits(['close', 'export', 'print'])

const grandTotal = computed(() => {
  return props.quotationData.reduce((acc, section) => acc + section.total, 0)
})

const closeModal = () => {
  emit('close')
}

const handleExport = () => {
  // 建立新的 workbook
  const wb = XLSX.utils.book_new()
  
  // 準備資料
  const worksheetData = []
  
  // 添加標題
  worksheetData.push(['工程估價單'])
  worksheetData.push([''])
  worksheetData.push(['日期：', props.currentDate])
  worksheetData.push([''])
  
  // 添加各區塊資料
  props.quotationData.forEach(section => {
    worksheetData.push([section.name])
    worksheetData.push(['項目', '數量', '單位', '單價', '小計'])
    
    section.sectionItemList.forEach(item => {
      worksheetData.push([
        item.itemName,
        item.qty,
        item.unit,
        item.price,
        item.price * item.qty
      ])
    })
    
    worksheetData.push(['', '', '', '合計', section.total])
    worksheetData.push([''])
  })
  
  // 添加總計
  worksheetData.push(['總計：', '', '', '', grandTotal.value])
  
  // 建立工作表
  const ws = XLSX.utils.aoa_to_sheet(worksheetData)
  
  // 設定欄寬
  ws['!cols'] = [
    { wch: 30 }, // 項目名稱
    { wch: 10 }, // 數量
    { wch: 8 },  // 單位
    { wch: 15 }, // 單價
    { wch: 15 }  // 小計
  ]
  
  // 添加工作表到 workbook
  XLSX.utils.book_append_sheet(wb, ws, '估價單')
  
  // 生成檔案並下載
  const fileName = `估價單_${new Date().toISOString().split('T')[0]}.xlsx`
  XLSX.writeFile(wb, fileName)
  
  emit('export')
}

const handlePrint = () => {
  window.print()
  emit('print')
}
</script>

<style scoped lang="scss">
/* 彈窗樣式 */
.modal-overlay {
  position: fixed;
  top: 0;
  left: 0;
  right: 0;
  bottom: 0;
  background-color: rgba(0, 0, 0, 0.5);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 1000;
}

.modal-content {
  background: white;
  border-radius: 8px;
  width: 90%;
  max-width: 800px;
  max-height: 90vh;
  overflow: hidden;
  display: flex;
  flex-direction: column;
}

.modal-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 20px;
  border-bottom: 1px solid #e5e7eb;
  
  h2 {
    margin: 0;
    font-size: 20px;
  }
  
  .close-btn {
    background: none;
    border: none;
    font-size: 24px;
    cursor: pointer;
    padding: 0;
    width: 30px;
    height: 30px;
    display: flex;
    align-items: center;
    justify-content: center;
    
    &:hover {
      background-color: #f9fafb;
      border-radius: 4px;
    }
  }
}

.modal-body {
  flex: 1;
  overflow-y: auto;
  padding: 20px;
}

.preview-content {
  .quotation-header {
    text-align: center;
    margin-bottom: 30px;
    
    h1 {
      font-size: 24px;
      margin: 0 0 10px 0;
    }
    
    p {
      margin: 0;
      color: #666;
    }
  }
  
  .preview-section {
    margin-bottom: 30px;
    
    h3 {
      font-size: 18px;
      margin: 0 0 15px 0;
      color: #333;
    }
  }
  
  .preview-table {
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 15px;
    
    th, td {
      border: 1px solid #ddd;
      padding: 8px 12px;
      text-align: left;
    }
    
    th {
      background-color: #f9fafb;
      font-weight: 600;
    }
    
    td:nth-child(2), td:nth-child(4), td:nth-child(5) {
      text-align: right;
    }
    
    .section-total-row {
      background-color: #f9fafb;
      font-weight: 600;
    }
  }
  
  .preview-total {
    text-align: right;
    margin-top: 20px;
    padding-top: 20px;
    border-top: 2px solid #333;
    
    h2 {
      margin: 0;
      color: #2563eb;
      font-size: 20px;
    }
  }
}

.modal-footer {
  display: flex;
  justify-content: flex-end;
  gap: 12px;
  padding: 20px;
  border-top: 1px solid #e5e7eb;
  
  button {
    height: 40px;
    padding: 8px 12px;
    border: 1px solid #e5e7eb;
    border-radius: 4px;
    cursor: pointer;
    background-color: white;
    transition: background-color 0.3s ease;
  }
  
  .export-btn {
    background-color: #2563eb;
    color: white;
    
    &:hover {
      background-color: #1d4ed8;
    }
  }
  
  .print-btn {
    background-color: #059669;
    color: white;
    
    &:hover {
      background-color: #047857;
    }
  }
}

@media print {
  .modal-overlay {
    position: static;
    background: none;
  }
  
  .modal-content {
    width: 100%;
    max-width: none;
    max-height: none;
    box-shadow: none;
  }
  
  .modal-header,
  .modal-footer {
    display: none;
  }
}
</style>
