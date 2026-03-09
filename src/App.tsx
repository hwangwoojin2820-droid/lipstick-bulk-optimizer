/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo } from 'react';
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer,
  LineChart, Line
} from 'recharts';
import * as XLSX from 'xlsx';
import {
  Plus, History, BarChart3, Settings, Trash2, Download, Search,
  Calendar, Factory, Package, Hash, Weight, ClipboardList, AlertCircle, TrendingDown, TrendingUp, Upload, CheckCircle2
} from 'lucide-react';
import { format, parseISO, subDays, isWithinInterval } from 'date-fns';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import type { ProductionRecord, ReferenceData } from './types';

// Utility for tailwind classes
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [records, setRecords] = useState<ProductionRecord[]>([]);
  const [referenceData, setReferenceData] = useState<ReferenceData[]>([]);
  const [activeTab, setActiveTab] = useState<'entry' | 'history' | 'analytics'>('entry');
  const [searchTerm, setSearchTerm] = useState('');
  const [isAutoFilled, setIsAutoFilled] = useState(false);
  const [dateFilter, setDateFilter] = useState({ start: format(subDays(new Date(), 30), 'yyyy-MM-dd'), end: format(new Date(), 'yyyy-MM-dd') });

  // Form state
  const [formData, setFormData] = useState<Omit<ProductionRecord, 'id' | 'createdAt'>>({
    date: format(new Date(), 'yyyy-MM-dd'),
    line: '1호기',
    itemName: '',
    bulkCode: '',
    lotNumber: '',
    inputBulkQty: 0,
    remainingBulkQty: 0,
    settingLossQty: 0,
    targetQty: 0,
    actualQty: 0,
    remarks: ''
  });

  // Load records from localStorage
  useEffect(() => {
    const savedRecords = localStorage.getItem('lipstick_production_records');
    const savedRef = localStorage.getItem('lipstick_reference_data');
    if (savedRecords) {
      try {
        setRecords(JSON.parse(savedRecords));
      } catch (e) {
        console.error('Failed to parse records', e);
      }
    }
    if (savedRef) {
      try {
        setReferenceData(JSON.parse(savedRef));
      } catch (e) {
        console.error('Failed to parse reference data', e);
      }
    }
  }, []);

  // Save records to localStorage
  useEffect(() => {
    localStorage.setItem('lipstick_production_records', JSON.stringify(records));
  }, [records]);

  useEffect(() => {
    localStorage.setItem('lipstick_reference_data', JSON.stringify(referenceData));
  }, [referenceData]);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws) as any[];

      const mappedData: ReferenceData[] = data.map(row => ({
        itemName: row['품목명'] || row['Item Name'] || '',
        line: row['생산호기'] || row['충전호기'] || row['Line'] || '1호기',
        bulkCode: row['벌크코드'] || row['Bulk Code'] || '',
        targetQty: parseFloat(row['지시수량'] || row['Target Qty'] || '0'),
        actualQty: parseFloat(row['생산수량'] || row['Actual Qty'] || '0')
      })).filter(item => item.itemName);

      setReferenceData(mappedData);
      alert(`${mappedData.length}건의 참조 데이터가 로드되었습니다.`);
    };
    reader.readAsBinaryString(file);
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>) => {
    const { name, value, type } = e.target;
    const val = type === 'number' ? parseFloat(value) || 0 : value;

    setFormData(prev => ({
      ...prev,
      [name]: val
    }));

    if (name === 'itemName' && value.length > 1) {
      const match = referenceData.find(ref =>
        ref.itemName.toLowerCase().includes(value.toLowerCase()) ||
        value.toLowerCase().includes(ref.itemName.toLowerCase())
      );

      if (match) {
        setFormData(prev => ({
          ...prev,
          itemName: match.itemName,
          line: match.line,
          bulkCode: match.bulkCode,
          targetQty: match.targetQty,
          actualQty: match.actualQty
        }));
        setIsAutoFilled(true);
        setTimeout(() => setIsAutoFilled(false), 3000);
      }
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const newRecord: ProductionRecord = {
      ...formData,
      id: crypto.randomUUID(),
      createdAt: Date.now()
    };
    setRecords(prev => [newRecord, ...prev]);
    setFormData(prev => ({
      ...prev,
      itemName: '',
      bulkCode: '',
      lotNumber: '',
      inputBulkQty: 0,
      remainingBulkQty: 0,
      settingLossQty: 0,
      targetQty: 0,
      actualQty: 0,
      remarks: ''
    }));
    setActiveTab('history');
  };

  const deleteRecord = (id: string) => {
    if (confirm('정말 삭제하시겠습니까?')) {
      setRecords(prev => prev.filter(r => r.id !== id));
    }
  };

  const filteredRecords = useMemo(() => {
    return records.filter(r => {
      const matchesSearch =
        r.itemName.toLowerCase().includes(searchTerm.toLowerCase()) ||
        r.bulkCode.toLowerCase().includes(searchTerm.toLowerCase()) ||
        r.lotNumber.toLowerCase().includes(searchTerm.toLowerCase());

      const isWithinDate = isWithinInterval(parseISO(r.date), {
        start: parseISO(dateFilter.start),
        end: parseISO(dateFilter.end)
      });

      return matchesSearch && isWithinDate;
    });
  }, [records, searchTerm, dateFilter]);

  const analytics = useMemo(() => {
    if (filteredRecords.length === 0) return null;

    const totalInput = filteredRecords.reduce((sum, r) => sum + r.inputBulkQty, 0);
    const totalRemaining = filteredRecords.reduce((sum, r) => sum + r.remainingBulkQty, 0);
    const totalActualQty = filteredRecords.reduce((sum, r) => sum + r.actualQty, 0);

    const wasteRate = (totalRemaining / totalInput) * 100;

    const itemEfficiency = filteredRecords.reduce((acc, r) => {
      if (!acc[r.itemName]) {
        acc[r.itemName] = { name: r.itemName, totalInput: 0, totalRemaining: 0, count: 0 };
      }
      acc[r.itemName].totalInput += r.inputBulkQty;
      acc[r.itemName].totalRemaining += r.remainingBulkQty;
      acc[r.itemName].count += 1;
      return acc;
    }, {} as Record<string, { name: string; totalInput: number; totalRemaining: number; count: number }>);

    const chartData = Object.values(itemEfficiency).map((item: { name: string; totalInput: number; totalRemaining: number; count: number }) => ({
      name: item.name,
      wasteRate: (item.totalRemaining / item.totalInput) * 100
    })).sort((a, b) => b.wasteRate - a.wasteRate).slice(0, 10);

    return {
      totalInput,
      totalRemaining,
      totalActualQty,
      wasteRate,
      chartData
    };
  }, [filteredRecords]);

  return (
    <div className="min-h-screen bg-[#F5F5F3] text-[#1A1A1A] font-sans">
      {/* Header */}
      <header className="bg-white border-b border-[#E5E5E5] px-6 py-4 flex justify-between items-center sticky top-0 z-10">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-[#1A1A1A] rounded-lg flex items-center justify-center">
            <Weight className="text-white w-6 h-6" />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-tight">립스틱 벌크 최적화 시스템</h1>
            <p className="text-xs text-[#666] uppercase tracking-widest font-medium">Lipstick Bulk Optimization Management</p>
          </div>
        </div>
        <div className="flex items-center gap-4">
          <div className="hidden md:flex items-center bg-[#F0F0F0] rounded-full px-4 py-2 border border-[#E5E5E5]">
            <Search className="w-4 h-4 text-[#999] mr-2" />
            <input
              type="text"
              placeholder="품목명, 벌크코드, 로트번호 검색..."
              className="bg-transparent border-none outline-none text-sm w-64"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
            />
          </div>
          <button className="p-2 hover:bg-[#F0F0F0] rounded-full transition-colors">
            <Settings className="w-5 h-5" />
          </button>
        </div>
      </header>

      <div className="flex">
        {/* Sidebar */}
        <nav className="w-64 bg-white border-r border-[#E5E5E5] h-[calc(100vh-73px)] sticky top-[73px] p-4 flex flex-col gap-2">
          <NavButton
            active={activeTab === 'entry'}
            onClick={() => setActiveTab('entry')}
            icon={<Plus className="w-5 h-5" />}
            label="생산 데이터 입력"
          />
          <NavButton
            active={activeTab === 'history'}
            onClick={() => setActiveTab('history')}
            icon={<History className="w-5 h-5" />}
            label="생산 이력 관리"
          />
          <NavButton
            active={activeTab === 'analytics'}
            onClick={() => setActiveTab('analytics')}
            icon={<BarChart3 className="w-5 h-5" />}
            label="데이터 분석"
          />

          <div className="mt-6 p-4 bg-[#F9F9F9] rounded-xl border border-[#E5E5E5]">
            <p className="text-[10px] uppercase tracking-widest text-[#999] font-bold mb-3 flex items-center gap-2">
              <Upload className="w-3 h-3" /> 실적 데이터 업로드
            </p>
            <label className="block w-full cursor-pointer">
              <div className="flex flex-col items-center justify-center py-4 border-2 border-dashed border-[#E5E5E5] rounded-lg hover:bg-white transition-all group">
                <Download className="w-6 h-6 text-[#999] group-hover:text-[#1A1A1A] mb-2" />
                <span className="text-[10px] font-bold text-[#666]">엑셀 파일 선택</span>
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  className="hidden"
                  onChange={handleFileUpload}
                />
              </div>
            </label>
            {referenceData.length > 0 && (
              <p className="text-[10px] text-emerald-600 font-bold mt-2 flex items-center gap-1">
                <CheckCircle2 className="w-3 h-3" /> {referenceData.length}개 품목 참조 중
              </p>
            )}
          </div>

          <div className="mt-auto pt-4 border-t border-[#E5E5E5]">
            <div className="p-4 bg-[#F9F9F9] rounded-xl border border-[#E5E5E5]">
              <p className="text-[10px] uppercase tracking-widest text-[#999] font-bold mb-2">System Status</p>
              <div className="flex items-center gap-2 text-xs font-medium text-[#1A1A1A]">
                <div className="w-2 h-2 bg-emerald-500 rounded-full animate-pulse" />
                데이터 저장됨 ({records.length}건)
              </div>
            </div>
          </div>
        </nav>

        {/* Main Content */}
        <main className="flex-1 p-8 overflow-auto">
          {activeTab === 'entry' && (
            <div className="max-w-4xl mx-auto">
              <div className="mb-8">
                <h2 className="text-3xl font-bold mb-2">생산 데이터 입력</h2>
                <p className="text-[#666]">생산 현장에서 발생한 벌크 투입 및 소모 데이터를 정확히 입력해주세요.</p>
              </div>

              <form onSubmit={handleSubmit} className="bg-white rounded-2xl border border-[#E5E5E5] shadow-sm overflow-hidden">
                <div className="p-8 grid grid-cols-1 md:grid-cols-2 gap-6">
                  {/* Basic Info */}
                  <div className="space-y-4">
                    <h3 className="text-sm font-bold uppercase tracking-widest text-[#999] mb-4 flex items-center gap-2">
                      <ClipboardList className="w-4 h-4" /> 기본 생산 정보
                    </h3>
                    <div className="grid grid-cols-2 gap-4">
                      <FormField label="생산일자" icon={<Calendar className="w-4 h-4" />}>
                        <input
                          type="date"
                          name="date"
                          value={formData.date}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                      <FormField label="생산호기" icon={<Factory className="w-4 h-4" />}>
                        <select
                          name="line"
                          value={formData.line}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                        >
                          {Array.from({ length: 12 }, (_, i) => `${i + 1}호기`).map(line => (
                            <option key={line} value={line}>{line}</option>
                          ))}
                        </select>
                      </FormField>
                    </div>
                    <FormField label="품목명" icon={<Package className="w-4 h-4" />}>
                      <div className="relative">
                        <input
                          type="text"
                          name="itemName"
                          placeholder="예: 벨벳 립스틱 #01 레드"
                          value={formData.itemName}
                          onChange={handleInputChange}
                          className={cn(
                            "w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none transition-all",
                            isAutoFilled && "ring-2 ring-emerald-500 bg-emerald-50"
                          )}
                          required
                        />
                        {isAutoFilled && (
                          <div className="absolute right-2 top-1/2 -translate-y-1/2 flex items-center gap-1 text-[10px] font-bold text-emerald-600 bg-white px-2 py-1 rounded-full shadow-sm border border-emerald-100">
                            <CheckCircle2 className="w-3 h-3" /> 자동 입력됨
                          </div>
                        )}
                      </div>
                    </FormField>
                    <div className="grid grid-cols-2 gap-4">
                      <FormField label="벌크코드" icon={<Hash className="w-4 h-4" />}>
                        <input
                          type="text"
                          name="bulkCode"
                          placeholder="B-2024-001"
                          value={formData.bulkCode}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                      <FormField label="로트번호" icon={<Hash className="w-4 h-4" />}>
                        <input
                          type="text"
                          name="lotNumber"
                          placeholder="L240309"
                          value={formData.lotNumber}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                    </div>
                  </div>

                  {/* Quantity Info */}
                  <div className="space-y-4">
                    <h3 className="text-sm font-bold uppercase tracking-widest text-[#999] mb-4 flex items-center gap-2">
                      <Weight className="w-4 h-4" /> 벌크 및 수량 정보
                    </h3>
                    <div className="grid grid-cols-2 gap-4">
                      <FormField label="투입 벌크량 (kg)">
                        <input
                          type="number"
                          step="0.01"
                          name="inputBulkQty"
                          value={formData.inputBulkQty}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                      <FormField label="남은 벌크량 (kg)">
                        <input
                          type="number"
                          step="0.01"
                          name="remainingBulkQty"
                          value={formData.remainingBulkQty}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                    </div>
                    <FormField label="세팅 벌크 로스량 (kg)">
                      <input
                        type="number"
                        step="0.01"
                        name="settingLossQty"
                        value={formData.settingLossQty}
                        onChange={handleInputChange}
                        className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                        required
                      />
                    </FormField>
                    <div className="grid grid-cols-2 gap-4">
                      <FormField label="지시수량 (pcs)">
                        <input
                          type="number"
                          name="targetQty"
                          value={formData.targetQty}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                      <FormField label="생산수량 (pcs)">
                        <input
                          type="number"
                          name="actualQty"
                          value={formData.actualQty}
                          onChange={handleInputChange}
                          className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none"
                          required
                        />
                      </FormField>
                    </div>
                  </div>
                </div>

                <div className="px-8 pb-8">
                  <FormField label="비고">
                    <textarea
                      name="remarks"
                      rows={2}
                      value={formData.remarks}
                      onChange={handleInputChange}
                      className="w-full p-2 bg-[#F9F9F9] border border-[#E5E5E5] rounded-lg focus:ring-2 focus:ring-[#1A1A1A] outline-none resize-none"
                      placeholder="특이사항 입력..."
                    />
                  </FormField>
                </div>

                <div className="bg-[#F9F9F9] px-8 py-4 border-t border-[#E5E5E5] flex justify-end">
                  <button
                    type="submit"
                    className="bg-[#1A1A1A] text-white px-8 py-3 rounded-full font-bold hover:bg-[#333] transition-all flex items-center gap-2 shadow-lg shadow-black/10"
                  >
                    <Plus className="w-5 h-5" /> 데이터 저장하기
                  </button>
                </div>
              </form>
            </div>
          )}

          {activeTab === 'history' && (
            <div className="space-y-6">
              <div className="flex justify-between items-end">
                <div>
                  <h2 className="text-3xl font-bold mb-2">생산 이력 관리</h2>
                  <p className="text-[#666]">과거 생산 데이터를 조회하고 수정할 수 있습니다.</p>
                </div>
                <div className="flex items-center gap-4">
                  <div className="flex items-center bg-white border border-[#E5E5E5] rounded-lg p-1">
                    <input
                      type="date"
                      value={dateFilter.start}
                      onChange={(e) => setDateFilter(prev => ({ ...prev, start: e.target.value }))}
                      className="text-sm p-1 outline-none"
                    />
                    <span className="px-2 text-[#999]">~</span>
                    <input
                      type="date"
                      value={dateFilter.end}
                      onChange={(e) => setDateFilter(prev => ({ ...prev, end: e.target.value }))}
                      className="text-sm p-1 outline-none"
                    />
                  </div>
                  <button className="flex items-center gap-2 px-4 py-2 bg-white border border-[#E5E5E5] rounded-lg text-sm font-medium hover:bg-[#F9F9F9]">
                    <Download className="w-4 h-4" /> 엑셀 다운로드
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-[#E5E5E5] shadow-sm overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-[#F9F9F9] border-b border-[#E5E5E5]">
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold">생산일자</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold">호기</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold">품목명 / 벌크코드</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold text-right">투입량 (kg)</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold text-right">폐기량 (kg)</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold text-right">폐기율 (%)</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold text-right">생산수량 (pcs)</th>
                        <th className="p-4 text-[10px] uppercase tracking-widest text-[#999] font-bold">관리</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredRecords.length > 0 ? (
                        filteredRecords.map(record => {
                          const wasteRate = (record.remainingBulkQty / record.inputBulkQty) * 100;
                          return (
                            <tr key={record.id} className="border-b border-[#F0F0F0] hover:bg-[#F9F9F9] transition-colors group">
                              <td className="p-4 text-sm font-medium">{record.date}</td>
                              <td className="p-4 text-sm">{record.line}</td>
                              <td className="p-4">
                                <p className="text-sm font-bold">{record.itemName}</p>
                                <p className="text-[10px] text-[#999] font-mono">{record.bulkCode} | LOT: {record.lotNumber}</p>
                              </td>
                              <td className="p-4 text-sm text-right font-mono">{record.inputBulkQty.toFixed(2)}</td>
                              <td className="p-4 text-sm text-right font-mono text-red-500">{record.remainingBulkQty.toFixed(2)}</td>
                              <td className="p-4 text-right">
                                <span className={cn(
                                  "text-xs font-bold px-2 py-1 rounded-full",
                                  wasteRate > 10 ? "bg-red-50 text-red-600" : "bg-emerald-50 text-emerald-600"
                                )}>
                                  {wasteRate.toFixed(1)}%
                                </span>
                              </td>
                              <td className="p-4 text-sm text-right font-mono">{record.actualQty.toLocaleString()}</td>
                              <td className="p-4">
                                <button
                                  onClick={() => deleteRecord(record.id)}
                                  className="p-2 text-[#999] hover:text-red-500 hover:bg-red-50 rounded-full transition-all opacity-0 group-hover:opacity-100"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              </td>
                            </tr>
                          );
                        })
                      ) : (
                        <tr>
                          <td colSpan={8} className="p-12 text-center text-[#999]">
                            <div className="flex flex-col items-center gap-2">
                              <AlertCircle className="w-12 h-12 opacity-20" />
                              <p>데이터가 없습니다. 새로운 생산 데이터를 입력해주세요.</p>
                            </div>
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {activeTab === 'analytics' && (
            <div className="space-y-8">
              <div>
                <h2 className="text-3xl font-bold mb-2">데이터 분석 및 최적화</h2>
                <p className="text-[#666]">벌크 폐기량을 분석하여 최적의 제조량을 제안합니다.</p>
              </div>

              {analytics ? (
                <>
                  {/* Summary Cards */}
                  <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
                    <StatCard
                      label="총 벌크 투입량"
                      value={`${analytics.totalInput.toFixed(1)} kg`}
                      icon={<Weight className="w-5 h-5" />}
                    />
                    <StatCard
                      label="총 벌크 폐기량"
                      value={`${analytics.totalRemaining.toFixed(1)} kg`}
                      icon={<TrendingDown className="w-5 h-5" />}
                      color="red"
                    />
                    <StatCard
                      label="평균 폐기율"
                      value={`${analytics.wasteRate.toFixed(1)}%`}
                      icon={<AlertCircle className="w-5 h-5" />}
                      color={analytics.wasteRate > 10 ? "red" : "emerald"}
                    />
                    <StatCard
                      label="총 생산수량"
                      value={`${analytics.totalActualQty.toLocaleString()} pcs`}
                      icon={<TrendingUp className="w-5 h-5" />}
                      color="indigo"
                    />
                  </div>

                  {/* Charts */}
                  <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                    <div className="bg-white p-6 rounded-2xl border border-[#E5E5E5] shadow-sm">
                      <h3 className="text-lg font-bold mb-6 flex items-center gap-2">
                        <TrendingDown className="w-5 h-5 text-red-500" /> 품목별 폐기율 TOP 10
                      </h3>
                      <div className="h-[300px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={analytics.chartData} layout="vertical" margin={{ left: 40 }}>
                            <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#F0F0F0" />
                            <XAxis type="number" unit="%" hide />
                            <YAxis dataKey="name" type="category" width={100} fontSize={10} />
                            <Tooltip
                              cursor={{ fill: '#F9F9F9' }}
                              contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}
                            />
                            <Bar dataKey="wasteRate" fill="#1A1A1A" radius={[0, 4, 4, 0]} barSize={20} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>

                    <div className="bg-white p-6 rounded-2xl border border-[#E5E5E5] shadow-sm">
                      <h3 className="text-lg font-bold mb-6 flex items-center gap-2">
                        <TrendingUp className="w-5 h-5 text-emerald-500" /> 일자별 생산 효율 추이
                      </h3>
                      <div className="h-[300px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <LineChart data={filteredRecords.slice().reverse()}>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#F0F0F0" />
                            <XAxis dataKey="date" fontSize={10} />
                            <YAxis fontSize={10} />
                            <Tooltip
                              contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)' }}
                            />
                            <Line type="monotone" dataKey="actualQty" stroke="#1A1A1A" strokeWidth={3} dot={{ r: 4, fill: '#1A1A1A' }} activeDot={{ r: 6 }} />
                          </LineChart>
                        </ResponsiveContainer>
                      </div>
                    </div>
                  </div>

                  {/* Optimization Suggestion */}
                  <div className="bg-[#1A1A1A] text-white p-8 rounded-2xl shadow-xl">
                    <div className="flex items-start gap-6">
                      <div className="w-16 h-16 bg-white/10 rounded-2xl flex items-center justify-center shrink-0">
                        <TrendingDown className="w-8 h-8 text-emerald-400" />
                      </div>
                      <div>
                        <h3 className="text-xl font-bold mb-2">벌크 제조량 최적화 제안</h3>
                        <p className="text-white/60 mb-6 max-w-2xl">
                          최근 30일간의 데이터를 분석한 결과, 평균 폐기율이 {analytics.wasteRate.toFixed(1)}%로 나타났습니다.
                          지시수량 대비 벌크 투입량을 현재보다 약 {(analytics.wasteRate - 2).toFixed(1)}% 줄여서 제조하는 것을 권장합니다.
                        </p>
                        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                          <div className="bg-white/5 p-4 rounded-xl border border-white/10">
                            <p className="text-[10px] uppercase tracking-widest text-white/40 font-bold mb-1">Estimated Savings</p>
                            <p className="text-2xl font-bold text-emerald-400">{(analytics.totalRemaining * 0.8).toFixed(1)} kg</p>
                            <p className="text-[10px] text-white/40">Next 30 days potential</p>
                          </div>
                          <div className="bg-white/5 p-4 rounded-xl border border-white/10">
                            <p className="text-[10px] uppercase tracking-widest text-white/40 font-bold mb-1">Target Waste Rate</p>
                            <p className="text-2xl font-bold">2.0%</p>
                            <p className="text-[10px] text-white/40">Industry standard benchmark</p>
                          </div>
                          <div className="bg-white/5 p-4 rounded-xl border border-white/10">
                            <p className="text-[10px] uppercase tracking-widest text-white/40 font-bold mb-1">Efficiency Score</p>
                            <p className="text-2xl font-bold">{(100 - analytics.wasteRate).toFixed(1)}/100</p>
                            <p className="text-[10px] text-white/40">Based on current performance</p>
                          </div>
                        </div>
                      </div>
                    </div>
                  </div>
                </>
              ) : (
                <div className="p-24 text-center bg-white rounded-2xl border border-[#E5E5E5] text-[#999]">
                  <BarChart3 className="w-16 h-16 mx-auto mb-4 opacity-20" />
                  <p className="text-lg font-medium">분석할 데이터가 충분하지 않습니다.</p>
                  <p>먼저 생산 데이터를 입력해주세요.</p>
                </div>
              )}
            </div>
          )}
        </main>
      </div>
    </div>
  );
}

function NavButton({ active, onClick, icon, label }: { active: boolean, onClick: () => void, icon: React.ReactNode, label: string }) {
  return (
    <button
      onClick={onClick}
      className={cn(
        "flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-bold transition-all",
        active
          ? "bg-[#1A1A1A] text-white shadow-lg shadow-black/10"
          : "text-[#666] hover:bg-[#F5F5F3] hover:text-[#1A1A1A]"
      )}
    >
      {icon}
      {label}
    </button>
  );
}

function FormField({ label, icon, children }: { label: string, icon?: React.ReactNode, children: React.ReactNode }) {
  return (
    <div className="space-y-1.5">
      <label className="text-xs font-bold text-[#1A1A1A] flex items-center gap-1.5">
        {icon} {label}
      </label>
      {children}
    </div>
  );
}

function StatCard({ label, value, icon, color = "default" }: { label: string, value: string, icon: React.ReactNode, color?: "default" | "red" | "emerald" | "indigo" }) {
  const colorClasses = {
    default: "bg-white text-[#1A1A1A]",
    red: "bg-red-50 text-red-600 border-red-100",
    emerald: "bg-emerald-50 text-emerald-600 border-emerald-100",
    indigo: "bg-indigo-50 text-indigo-600 border-indigo-100"
  };

  return (
    <div className={cn("p-6 rounded-2xl border border-[#E5E5E5] shadow-sm", colorClasses[color])}>
      <div className="flex justify-between items-start mb-4">
        <p className="text-[10px] uppercase tracking-widest font-bold opacity-60">{label}</p>
        <div className="opacity-40">{icon}</div>
      </div>
      <p className="text-2xl font-bold tracking-tight">{value}</p>
    </div>
  );
}
