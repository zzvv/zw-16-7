<template>
  <div>
    <el-row justify="space-between" class="mb-4">
      <el-input v-model="keyword" placeholder="搜索SKU编码/名称" clearable style="width: 220px" @keyup.enter="load" />
      <div>
        <el-button @click="downloadTemplate" :icon="Download">下载模板</el-button>
        <el-button type="success" @click="importDialogVisible = true" :icon="UploadFilled">批量导入</el-button>
        <el-button type="primary" @click="dialogVisible = true" :icon="Plus">新增SKU</el-button>
      </div>
    </el-row>

    <el-table :data="skus" border v-loading="loading">
      <el-table-column prop="code" label="编码" width="120" />
      <el-table-column prop="name" label="名称" />
      <el-table-column prop="barcode" label="条码" width="140" />
      <el-table-column prop="category" label="分类" width="120" />
      <el-table-column prop="spec" label="规格" />
      <el-table-column prop="unit" label="单位" width="70" />
      <el-table-column prop="weight_kg" label="重量(kg)" width="100" />
      <el-table-column prop="shelf_life_days" label="保质期(天)" width="100" />
      <el-table-column prop="warning_days" label="预警天数" width="100" />
      <el-table-column label="操作" width="120">
        <template #default="{ row }">
          <el-button type="danger" size="small" text @click="del(row)">删除</el-button>
        </template>
      </el-table-column>
    </el-table>

    <el-dialog v-model="dialogVisible" title="新增SKU" width="500px">
      <el-form :model="form" label-width="100px">
        <el-form-item label="编码" required><el-input v-model="form.code" /></el-form-item>
        <el-form-item label="名称" required><el-input v-model="form.name" /></el-form-item>
        <el-form-item label="条码"><el-input v-model="form.barcode" /></el-form-item>
        <el-form-item label="分类"><el-input v-model="form.category" /></el-form-item>
        <el-form-item label="规格"><el-input v-model="form.spec" /></el-form-item>
        <el-form-item label="单位"><el-input v-model="form.unit" /></el-form-item>
        <el-form-item label="重量(kg)"><el-input-number v-model="form.weight_kg" :min="0" :precision="3" style="width: 100%" /></el-form-item>
        <el-form-item label="保质期(天)"><el-input-number v-model="form.shelf_life_days" :min="0" style="width: 100%" /></el-form-item>
        <el-form-item label="预警天数"><el-input-number v-model="form.warning_days" :min="0" style="width: 100%" /></el-form-item>
      </el-form>
      <template #footer>
        <el-button @click="dialogVisible = false">取消</el-button>
        <el-button type="primary" @click="submit">确定</el-button>
      </template>
    </el-dialog>

    <el-dialog v-model="importDialogVisible" title="批量导入SKU" width="700px" :close-on-click-modal="false">
      <el-alert
        v-if="importResult === null"
        type="info"
        :closable="false"
        class="mb-3"
      >
        <template #title>
          请先下载导入模板，按照模板格式填写后上传Excel文件。<br>
          必填项：<b>编码、名称</b>；编码和条码不能重复。
        </template>
      </el-alert>

      <div v-if="importResult === null">
        <el-upload
          ref="uploadRef"
          drag
          action=""
          :auto-upload="false"
          :on-change="handleFileChange"
          :file-list="fileList"
          :limit="1"
          accept=".xlsx,.xls"
          :on-exceed="() => ElMessage.warning('只能上传一个文件')"
        >
          <el-icon class="el-icon--upload"><upload-filled /></el-icon>
          <div class="el-upload__text">将Excel文件拖到此处，或<em>点击上传</em></div>
          <template #tip>
            <div class="el-upload__tip">仅支持 .xlsx / .xls 格式</div>
          </template>
        </el-upload>
      </div>

      <div v-else>
        <el-row :gutter="20" class="mb-4">
          <el-col :span="12">
            <el-statistic title="成功导入" :value="importResult.success_count">
              <template #suffix><span style="color: #67c23a"> 条</span></template>
            </el-statistic>
          </el-col>
          <el-col :span="12">
            <el-statistic title="失败数量" :value="importResult.fail_count">
              <template #suffix><span style="color: #f56c6c"> 条</span></template>
            </el-statistic>
          </el-col>
        </el-row>

        <div v-if="importResult.fail_count > 0">
          <el-alert type="warning" :closable="false" class="mb-3">
            <template #title>
              <div style="display: flex; justify-content: space-between; align-items: center;">
                <span>共 {{ importResult.fail_count }} 条数据导入失败，请查看下方详情</span>
                <el-button size="small" type="warning" @click="downloadErrorReport">下载错误报告</el-button>
              </div>
            </template>
          </el-alert>
          <el-table :data="importResult.errors" border max-height="300">
            <el-table-column prop="row" label="行号" width="80" align="center" />
            <el-table-column prop="code" label="编码" width="120" />
            <el-table-column prop="name" label="名称" width="150" />
            <el-table-column label="错误原因">
              <template #default="{ row }">
                <el-tag v-for="(e, idx) in row.errors" :key="idx" type="danger" size="small" effect="plain" class="mr-1 mb-1">
                  {{ e }}
                </el-tag>
              </template>
            </el-table-column>
          </el-table>
        </div>
      </div>

      <template #footer>
        <template v-if="importResult === null">
          <el-button @click="importDialogVisible = false">取消</el-button>
          <el-button type="primary" @click="doImport" :loading="importing" :disabled="!selectedFile">开始导入</el-button>
        </template>
        <template v-else>
          <el-button @click="resetImport">继续导入</el-button>
          <el-button type="primary" @click="closeImportDialog">完成</el-button>
        </template>
      </template>
    </el-dialog>
  </div>
</template>

<script setup>
import { ref, onMounted, nextTick } from 'vue'
import { Plus, Download, UploadFilled } from '@element-plus/icons-vue'
import { ElMessage, ElMessageBox } from 'element-plus'
import request from '../api/request.js'

const loading = ref(false)
const skus = ref([])
const keyword = ref('')
const dialogVisible = ref(false)
const form = ref({
  code: '', name: '', barcode: '', category: '', spec: '',
  unit: '件', weight_kg: 0, shelf_life_days: 0, warning_days: 7
})

const importDialogVisible = ref(false)
const importing = ref(false)
const fileList = ref([])
const selectedFile = ref(null)
const uploadRef = ref(null)
const importResult = ref(null)

async function load() {
  loading.value = true
  skus.value = await request.get('/skus', { params: { keyword: keyword.value } })
  loading.value = false
}

async function submit() {
  if (!form.value.code.trim()) return ElMessage.warning('请输入编码')
  if (!form.value.name.trim()) return ElMessage.warning('请输入名称')
  await request.post('/skus', form.value)
  ElMessage.success('创建成功')
  dialogVisible.value = false
  resetForm()
  load()
}

function resetForm() {
  form.value = {
    code: '', name: '', barcode: '', category: '', spec: '',
    unit: '件', weight_kg: 0, shelf_life_days: 0, warning_days: 7
  }
}

async function del(row) {
  await ElMessageBox.confirm(`确认删除SKU [${row.code}] ${row.name}？`, '提示')
  await request.delete(`/skus/${row.id}`)
  ElMessage.success('删除成功')
  load()
}

function handleFileChange(file) {
  selectedFile.value = file.raw
  fileList.value = [file]
}

async function downloadTemplate() {
  try {
    const res = await fetch('/api/skus/import/template', {
      headers: { Authorization: `Bearer ${localStorage.getItem('token')}` }
    })
    if (!res.ok) throw new Error('下载失败')
    const blob = await res.blob()
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = 'sku_import_template.xlsx'
    document.body.appendChild(a)
    a.click()
    document.body.removeChild(a)
    URL.revokeObjectURL(url)
  } catch (e) {
    ElMessage.error(e.message || '下载模板失败')
  }
}

async function doImport() {
  if (!selectedFile.value) {
    ElMessage.warning('请先选择文件')
    return
  }
  importing.value = true
  try {
    const fd = new FormData()
    fd.append('file', selectedFile.value)
    const res = await request.post('/skus/import', fd, {
      headers: { 'Content-Type': 'multipart/form-data' }
    })
    importResult.value = res
    if (res.success_count > 0) {
      ElMessage.success(`成功导入 ${res.success_count} 条SKU`)
    }
    if (res.fail_count > 0) {
      ElMessage.warning(`有 ${res.fail_count} 条数据导入失败`)
    }
    if (res.success_count > 0) {
      await load()
    }
  } catch (e) {
    // error handled by interceptor
  } finally {
    importing.value = false
  }
}

async function downloadErrorReport() {
  if (!importResult.value?.report_token) {
    ElMessage.error('错误报告不可用')
    return
  }
  try {
    const res = await fetch(`/api/skus/import/report/${importResult.value.report_token}`, {
      headers: { Authorization: `Bearer ${localStorage.getItem('token')}` }
    })
    if (!res.ok) throw new Error('下载失败')
    const blob = await res.blob()
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `sku_import_errors_${Date.now()}.xlsx`
    document.body.appendChild(a)
    a.click()
    document.body.removeChild(a)
    URL.revokeObjectURL(url)
  } catch (e) {
    ElMessage.error(e.message || '下载错误报告失败')
  }
}

function resetImport() {
  importResult.value = null
  selectedFile.value = null
  fileList.value = []
  if (uploadRef.value) {
    uploadRef.value.clearFiles()
  }
}

function closeImportDialog() {
  importDialogVisible.value = false
  nextTick(resetImport)
}

onMounted(load)
</script>

<style scoped>
.mb-1 { margin-bottom: 4px; }
.mr-1 { margin-right: 4px; }
.mb-3 { margin-bottom: 16px; }
.mb-4 { margin-bottom: 16px; }
.el-upload-dragger { width: 100%; }
</style>
