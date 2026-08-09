<template>
  <div id="app" class="app-layout">
    <div class="designer-area">
      <Designer
        :styleInfo="styleInfo"
        :config="config"
        :spreadOptions="spreadOptions"
        @designerInitialized="designerInitialized"
      >
      </Designer>
    </div>
    <div class="sidebar">
      <button class="sidebar-btn" @click="onStandardCurveCheck">
        标准曲线核查
      </button>
      <button class="sidebar-btn" @click="onQualityControlSampleCheck">
        质控样检查
      </button>
      <button class="sidebar-btn" @click="onSpikedSampleCheck">
        加标样检查
      </button>
      <button class="sidebar-btn" @click="onParallelSampleCheck">
        平行样检查
      </button>
      <button class="sidebar-btn" @click="onBlankSampleCheck">
        全程序空白检查
      </button>
      <button class="sidebar-btn" @click="onAllCheck">一键执行全部</button>
    </div>
  </div>
</template>

<script setup lang="ts">
import "@grapecity-software/spread-sheets/styles/gc.spread.sheets.excel2013white.css";
import "@grapecity-software/spread-sheets-designer/styles/gc.spread.sheets.designer.min.css";
import * as GC from "@grapecity-software/spread-sheets";
import "@grapecity-software/spread-sheets-print";
import "@grapecity-software/spread-sheets-shapes";
import "@grapecity-software/spread-sheets-charts";
import "@grapecity-software/spread-sheets-slicers";
import "@grapecity-software/spread-sheets-pivot-addon";
import "@grapecity-software/spread-sheets-tablesheet";
import "@grapecity-software/spread-sheets-ganttsheet";
import "@grapecity-software/spread-sheets-reportsheet-addon";
import "@grapecity-software/spread-sheets-formula-panel";
import "@grapecity-software/spread-sheets-io";
import "@grapecity-software/spread-excelio";
import "@grapecity-software/spread-sheets-designer-resources-cn";
import "@grapecity-software/spread-sheets-collaboration-addon";
import ExcelIOModule from "@grapecity-software/spread-excelio";
import _Designer from "@grapecity-software/spread-sheets-designer-vue";
const Designer = ((_Designer as any).default || _Designer) as typeof _Designer;
import { standardCurveCheck } from "./utils/one";
import { qualityControlSampleCheck } from "./utils/two";
import { spikedSampleCheck } from "./utils/three";
import { parallelSampleCheck } from "./utils/four";
import { blankSampleCheck } from "./utils/five";

let spreadRef: GC.Spread.Sheets.Workbook | null = null;

// 禁用 eslint 的 @typescript-eslint/no-explicit-any 规则
const config = (GC.Spread.Sheets as any).Designer.DefaultConfig;

if (config.ribbon[0].buttonGroups[0].commandGroup.children[0] !== "Welcome") {
  config.commandMap = {
    Welcome: {
      title: "Welcome",
      text: "Welcome",
      iconClass: "ribbon-button-welcome",
      bigButton: true,
      commandName: "Welcome",
      execute: async () => {
        alert("欢迎使用新的设计器。");
      },
    },
  };

  // 禁用 eslint 的 @typescript-eslint/no-explicit-any 规则
  (config as any).ribbon[0].buttonGroups.unshift({
    label: "NewDesigner",
    thumbnailClass: "welcome",
    commandGroup: {
      children: [
        {
          direction: "vertical",
          commands: ["Welcome"],
        },
      ],
    },
  });
}

const styleInfo = { height: "98vh", width: "100%" };
const spreadOptions = {
  sheetCount: 3,
};

async function designerInitialized(value: any) {
  // console.log(value);
  const spread: GC.Spread.Sheets.Workbook = value.getWorkbook();
  spreadRef = spread;

  const res = await fetch("/data.xlsx");
  const blob = await res.blob();
  const excelIO = new (ExcelIOModule as any).IO();
  excelIO.open(
    blob,
    (json: any) => spread.fromJSON(json),
    (err: any) => alert("加载失败: " + err?.errorMessage),
  );
}

function onStandardCurveCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  standardCurveCheck(spreadRef);
}

function onQualityControlSampleCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  qualityControlSampleCheck(spreadRef);
}

function onSpikedSampleCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  spikedSampleCheck(spreadRef);
}

function onParallelSampleCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  parallelSampleCheck(spreadRef);
}

function onBlankSampleCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  blankSampleCheck(spreadRef);
}

function onAllCheck() {
  if (!spreadRef) return alert("Designer 尚未初始化");
  standardCurveCheck(spreadRef);
  qualityControlSampleCheck(spreadRef);
  spikedSampleCheck(spreadRef);
  parallelSampleCheck(spreadRef);
  blankSampleCheck(spreadRef);
}
</script>

<style>
.app-layout {
  display: flex;
  height: 100vh;
  overflow: hidden;
}

.designer-area {
  flex: 1;
  min-width: 0;
}

.sidebar {
  width: 160px;
  background: #f5f5f5;
  border-left: 1px solid #ddd;
  padding: 12px 10px;
  display: flex;
  flex-direction: column;
  gap: 10px;
  overflow-y: auto;
}

.sidebar-btn {
  padding: 10px 8px;
  font-size: 13px;
  border: 1px solid #ccc;
  border-radius: 4px;
  background: #fff;
  cursor: pointer;
  transition: background 0.2s;
}

.sidebar-btn:hover:not(:disabled) {
  background: #e3f2fd;
  border-color: #1976d2;
}

.sidebar-btn:disabled {
  color: #bbb;
  cursor: not-allowed;
}
</style>
