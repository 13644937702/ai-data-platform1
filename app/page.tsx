"use client";

import React, { useState } from "react";
import * as XLSX from "xlsx";
import {
  BarChart,
  Bar,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
} from "recharts";

type FrequencyResult = Array<{ value: string; frequency: number; percent: string }>;
type DescriptiveResult = {
  count: number;
  mean: string;
  median: string;
  min: number;
  max: number;
  stdDev: string;
  q1: string;
  q3: string;
} | null;
type ChiSquareResult = {
  chi2: number;
  df: number;
  observed: number[][];
  rowCats: string[];
  colCats: string[];
};
type CrossTabResult = Array<{ group: string; mean: string; count: number }>;
type AnalysisResult = FrequencyResult | DescriptiveResult | ChiSquareResult | CrossTabResult | null;

// 统计分析工具函数（纯前端实现）
const analyze = {
  // 频率分析：分类变量频数统计
  frequency: (data: any[], columnKey: string) => {
    const counts: Record<string, number> = {};
    data.forEach((row) => {
      const val = row[columnKey]?.toString() || "(空)";
      counts[val] = (counts[val] || 0) + 1;
    });
    const total = data.length;
    return Object.entries(counts).map(([value, freq]) => ({
      value,
      frequency: freq,
      percent: ((freq / total) * 100).toFixed(2) + "%",
    }));
  },

  // 描述统计：数值变量
  descriptive: (data: any[], columnKey: string) => {
    const nums = data
      .map((row) => parseFloat(row[columnKey]))
      .filter((v) => !isNaN(v));
    if (nums.length === 0) return null;

    const sum = nums.reduce((a, b) => a + b, 0);
    const mean = sum / nums.length;
    const sorted = [...nums].sort((a, b) => a - b);
    const median = sorted[Math.floor(sorted.length / 2)];
    const min = sorted[0];
    const max = sorted[sorted.length - 1];
    const variance =
      nums.reduce((acc, val) => acc + Math.pow(val - mean, 2), 0) /
      (nums.length - 1);
    const stdDev = Math.sqrt(variance);
    const q1 = sorted[Math.floor(nums.length * 0.25)];
    const q3 = sorted[Math.floor(nums.length * 0.75)];

    return {
      count: nums.length,
      mean: mean.toFixed(4),
      median: median.toFixed(4),
      min,
      max,
      stdDev: stdDev.toFixed(4),
      q1: q1.toFixed(4),
      q3: q3.toFixed(4),
    };
  },

  // 卡方检验：两个分类变量
  chiSquare: (data: any[], col1: string, col2: string) => {
    const table: Map<string, Map<string, number>> = new Map();
    const rows1 = new Set<string>();
    const rows2 = new Set<string>();

    data.forEach((row) => {
      const v1 = row[col1]?.toString() || "(空)";
      const v2 = row[col2]?.toString() || "(空)";
      rows1.add(v1);
      rows2.add(v2);
      if (!table.has(v1)) table.set(v1, new Map());
      const inner = table.get(v1)!;
      inner.set(v2, (inner.get(v2) || 0) + 1);
    });

    const cats1 = Array.from(rows1);
    const cats2 = Array.from(rows2);
    const observed = cats1.map((r) => cats2.map((c) => table.get(r)?.get(c) || 0));

    const rowSums = observed.map((row) => row.reduce((a, b) => a + b, 0));
    const colSums = cats2.map((_, i) => observed.reduce((sum, row) => sum + row[i], 0));
    const total = rowSums.reduce((a, b) => a + b, 0);
    let chi2 = 0;
    observed.forEach((row, i) => {
      row.forEach((obs, j) => {
        const exp = (rowSums[i] * colSums[j]) / total;
        if (exp > 0) chi2 += Math.pow(obs - exp, 2) / exp;
      });
    });
    const df = (cats1.length - 1) * (cats2.length - 1);

    return { chi2, df, observed, rowCats: cats1, colCats: cats2 };
  },

  // 交叉分析（分组均值）
  crossTabMean: (data: any[], groupCol: string, valueCol: string) => {
    const groups: Record<string, { sum: number; count: number }> = {};
    data.forEach((row) => {
      const group = row[groupCol]?.toString() || "(空)";
      const val = parseFloat(row[valueCol]);
      if (isNaN(val)) return;
      if (!groups[group]) groups[group] = { sum: 0, count: 0 };
      groups[group].sum += val;
      groups[group].count += 1;
    });
    return Object.entries(groups).map(([group, { sum, count }]) => ({
      group,
      mean: (sum / count).toFixed(4),
      count,
    }));
  },
};

const COLORS = ["#0088FE", "#00C49F", "#FFBB28", "#FF8042", "#8884D8"];

export default function Home() {
  const [data, setData] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [fileName, setFileName] = useState("");
  const [viewMode, setViewMode] = useState<"preview" | "analysis">("preview");

  // 分析状态
  const [method, setMethod] = useState<"frequency" | "descriptive" | "chisquare" | "crosstab">("frequency");
  const [selectedCol, setSelectedCol] = useState<string>("");
  const [selectedCol2, setSelectedCol2] = useState<string>("");
  const [analysisResult, setAnalysisResult] = useState<AnalysisResult>(null);
  const [chartType, setChartType] = useState<"bar" | "pie">("bar");

  // 处理文件上传
const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
  const file = e.target.files?.[0];
  if (!file) return;
  setFileName(file.name);

  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const buffer = ev.target?.result;
      const wb = XLSX.read(buffer, { type: "array" });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];

      // 使用 header: 1 获取原始二维数组，手动处理列名
      const rawData: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1 });
      if (rawData.length === 0) {
        alert("Excel 文件没有数据");
        return;
      }

      const headers = rawData[0].map((cell: any, idx: number) =>
        cell?.toString() || `列${idx + 1}`
      );
      const rows = rawData.slice(1);
      const jsonData = rows.map(row => {
        const obj: any = {};
        headers.forEach((h, i) => { obj[h] = row[i]; });
        return obj;
      });

      setData(jsonData);
      setColumns(headers);
      setSelectedCol(headers[0] || "");
      setSelectedCol2(headers.length > 1 ? headers[1] : headers[0] || "");
      setAnalysisResult(null);
    } catch (error) {
      console.error("解析 Excel 失败", error);
      alert("文件解析失败，请检查格式");
    }
  };
  reader.readAsArrayBuffer(file);
};
// 过滤掉元数据行，返回仅包含真实试次的数据
const getTrialData = (fullData: any[]): any[] => {
  if (fullData.length === 0) return [];

  // 过滤条件：判断一行是否为有效试次数据
  const isTrialRow = (row: any): boolean => {
    // 获取所有非空值
    const nonEmptyCount = Object.values(row).filter(
      v => v !== null && v !== undefined && v !== ''
    ).length;

    // 1. 至少需要 3 个非空字段（根据您的数据结构，试次通常填满大部分列）
    if (nonEmptyCount < 3) return false;

    // 2. 第一列的值不能是纯中文、不能太长、不能包含特殊日期格式
    const firstVal = String(Object.values(row)[0] || '');
    if (firstVal.length > 20) return false;                // 过长文本通常是元数据
    if (/[\u4e00-\u9fa5]/.test(firstVal)) return false;    // 包含中文
    if (/\d{4}-\d{2}-\d{2}/.test(firstVal)) return false;  // 包含日期格式 2025-12-04
    if (/[_?^()]/.test(firstVal)) return false;            // 包含特殊符号

    return true;
  };

  return fullData.filter(isTrialRow);
};
  // 执行分析
  const runAnalysis = () => {
  if (!selectedCol) return alert("请选择分析列");
  if (data.length === 0) return alert("请先上传数据");

  const trialData = getTrialData(data);   // 👈 就在这一行的下面添加日志
  console.log(`原始数据行数: ${data.length}, 试次数据行数: ${trialData.length}`);

  if (trialData.length === 0) {
    alert("未检测到有效的试次数据，无法进行分析。");
    return;
  }

  let result: any;
  switch (method) {
    case "frequency":
      result = analyze.frequency(trialData, selectedCol);
      break;
    case "descriptive":
      result = analyze.descriptive(trialData, selectedCol);
      break;
    case "chisquare":
      if (!selectedCol2) return alert("卡方检验需要选择两个分类变量");
      result = analyze.chiSquare(trialData, selectedCol, selectedCol2);
      break;
    case "crosstab":
      if (!selectedCol2) return alert("交叉表需要选择分组列和数值列");
      result = analyze.crossTabMean(trialData, selectedCol, selectedCol2);
      break;
  }
  setAnalysisResult(result);
};

  // 渲染图表
  const renderChart = () => {
  if (!analysisResult) return null;

  if (method === "frequency" && Array.isArray(analysisResult)) {
    const chartData = (analysisResult as FrequencyResult).map((item) => ({
      name: item.value,
      value: item.frequency,
    }));
    if (chartType === "bar") {
      return (
        <ResponsiveContainer width="100%" height={300}>
          <BarChart data={chartData}>
            <CartesianGrid strokeDasharray="3 3" />
            <XAxis dataKey="name" />
            <YAxis />
            <Tooltip />
            <Legend />
            <Bar dataKey="value" fill="#8884d8" />
          </BarChart>
        </ResponsiveContainer>
      );
    } else {
      return (
        <ResponsiveContainer width="100%" height={300}>
          <PieChart>
            <Pie
              data={chartData}
              dataKey="value"
              nameKey="name"
              cx="50%"
              cy="50%"
              outerRadius={100}
              label
            >
              {chartData.map((entry, index) => (
                <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
              ))}
            </Pie>
            <Tooltip />
          </PieChart>
        </ResponsiveContainer>
      );
    }
  }

  if (method === "crosstab" && Array.isArray(analysisResult)) {
    return (
      <ResponsiveContainer width="100%" height={300}>
        <BarChart data={analysisResult as CrossTabResult}>
          <CartesianGrid strokeDasharray="3 3" />
          <XAxis dataKey="group" />
          <YAxis />
          <Tooltip />
          <Legend />
          <Bar dataKey="mean" fill="#82ca9d" />
        </BarChart>
      </ResponsiveContainer>
    );
  }

  return <p>该分析方法暂不支持图表展示</p>;
};

  return (
    <div style={{ padding: 20, fontFamily: "sans-serif" }}>
      <h1>📊 AI数据分析平台 V2</h1>

      {/* 文件上传 */}
      <div style={{ marginBottom: 20 }}>
        <input type="file" accept=".xlsx,.xls,.csv" onChange={handleFileUpload} />
        {fileName && <span style={{ marginLeft: 10 }}>📁 {fileName}</span>}
      </div>

      {/* 模式切换 */}
      <div style={{ marginBottom: 20 }}>
        <button
          onClick={() => setViewMode("preview")}
          style={{
            padding: "8px 16px",
            background: viewMode === "preview" ? "#0070f3" : "#eaeaea",
            color: viewMode === "preview" ? "white" : "black",
            border: "none",
            borderRadius: 4,
            marginRight: 10,
            cursor: "pointer",
          }}
        >
          数据预览
        </button>
        <button
          onClick={() => setViewMode("analysis")}
          style={{
            padding: "8px 16px",
            background: viewMode === "analysis" ? "#0070f3" : "#eaeaea",
            color: viewMode === "analysis" ? "white" : "black",
            border: "none",
            borderRadius: 4,
            cursor: "pointer",
          }}
        >
          数据分析
        </button>
      </div>

      {/* 内容区域 */}
      {viewMode === "preview" ? (
        <>
          <p style={{ fontSize: 12, opacity: 0.7 }}>Powered by AI Data Analysis Engine V1</p >
          {data.length > 0 && (
            <div style={{ marginTop: 20, overflowX: "auto" }}>
              <h3>数据预览（前100行）</h3>
              <table border={1} cellPadding={6} style={{ borderCollapse: "collapse" }}>
                <thead>
                  <tr>
                    {columns.map((col) => (
                      <th key={col}>{col}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {data.slice(0, 100).map((row, i) => (
                    <tr key={i}>
                      {columns.map((col) => (
                        <td key={col}>{row[col]}</td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </>
      ) : (
        <div style={{ marginTop: 20 }}>
          <h3>🔍 分析配置</h3>
          <div style={{ display: "flex", gap: 20, flexWrap: "wrap", marginBottom: 20 }}>
            <div>
              <label>分析方法：</label>
              <select value={method} onChange={(e) => setMethod(e.target.value as any)}>
                <option value="frequency">频率分析</option>
                <option value="descriptive">描述统计</option>
                <option value="chisquare">卡方检验</option>
                <option value="crosstab">交叉表（分组均值）</option>
              </select>
            </div>

            <div>
              <label>{method === "crosstab" ? "分组列" : "分析列"}：</label>
              <select value={selectedCol} onChange={(e) => setSelectedCol(e.target.value)}>
                {columns.map((col) => (
                  <option key={col} value={col}>
                    {col}
                  </option>
                ))}
              </select>
            </div>

            {(method === "chisquare" || method === "crosstab") && (
              <div>
                <label>{method === "chisquare" ? "第二分类列" : "数值列"}：</label>
                <select value={selectedCol2} onChange={(e) => setSelectedCol2(e.target.value)}>
                  {columns.map((col) => (
                    <option key={col} value={col}>
                      {col}
                    </option>
                  ))}
                </select>
              </div>
            )}

            <button onClick={runAnalysis} style={{ padding: "8px 20px", background: "#0070f3", color: "white", border: "none", borderRadius: 4 }}>
              执行分析
            </button>
          </div>

          {/* 分析结果 */}
          {analysisResult && (
            <div style={{ marginTop: 30 }}>
              <h3>📈 分析结果</h3>

              {/* 图表选项 */}
              {(method === "frequency" || method === "crosstab") && (
                <div style={{ marginBottom: 15 }}>
                  <label>图表类型：</label>
                  <select value={chartType} onChange={(e) => setChartType(e.target.value as any)}>
                    <option value="bar">柱状图</option>
                    {method === "frequency" && <option value="pie">饼图</option>}
                  </select>
                </div>
              )}

              {renderChart()}

              {/* 结果表格 */}
              {method === "frequency" && Array.isArray(analysisResult) && (
                <table border={1} cellPadding={6} style={{ marginTop: 20 }}>
                  <thead>
                    <tr>
                      <th>类别</th>
                      <th>频数</th>
                      <th>百分比</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(analysisResult as FrequencyResult).map((item, i) => (
                      <tr key={i}>
                        <td>{item.value}</td>
                        <td>{item.frequency}</td>
                        <td>{item.percent}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}

              {method === "descriptive" && analysisResult && (
                <table border={1} cellPadding={6}>
                  <tbody>
                    <tr><td><strong>样本量 (count)</strong></td><td>{(analysisResult as any).count}</td></tr>
                    <tr><td><strong>均值 (mean)</strong></td><td>{(analysisResult as any).mean}</td></tr>
                    <tr><td><strong>中位数 (median)</strong></td><td>{(analysisResult as any).median}</td></tr>
                    <tr><td><strong>最小值 (min)</strong></td><td>{(analysisResult as any).min}</td></tr>
                    <tr><td><strong>最大值 (max)</strong></td><td>{(analysisResult as any).max}</td></tr>
                    <tr><td><strong>标准差 (stdDev)</strong></td><td>{(analysisResult as any).stdDev}</td></tr>
                    <tr><td><strong>第一四分位数 (q1)</strong></td><td>{(analysisResult as any).q1}</td></tr>
                    <tr><td><strong>第三四分位数 (q3)</strong></td><td>{(analysisResult as any).q3}</td></tr>
                  </tbody>
                </table>
              )}

              {method === "chisquare" && analysisResult && (
                <div>
                  <p>
                    <strong>卡方值：</strong> {(analysisResult as ChiSquareResult).chi2.toFixed(4)} &nbsp;&nbsp;
                    <strong>自由度：</strong> {(analysisResult as ChiSquareResult).df}
                  </p >
                  <p style={{ fontSize: 14, color: "#666" }}>（观测频数表格展示略）</p >
                </div>
              )}

              {method === "crosstab" && Array.isArray(analysisResult) && (
                <table border={1} cellPadding={6} style={{ marginTop: 20 }}>
                  <thead>
                    <tr>
                      <th>分组</th>
                      <th>均值</th>
                      <th>样本量</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(analysisResult as CrossTabResult).map((item, i) => (
                      <tr key={i}>
                        <td>{item.group}</td>
                        <td>{item.mean}</td>
                        <td>{item.count}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}