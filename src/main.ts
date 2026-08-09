import { createApp } from "vue";
import App from "./App.vue";

// SpreadJS 核心模块必须在 main.ts 中作为副作用最先加载，
// 确保 spread-sheets 在 spread-sheets-designer 之前初始化
import * as GC from "@grapecity-software/spread-sheets";
(window as any).__spreadGC = GC;

createApp(App).mount("#app");
