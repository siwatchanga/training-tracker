import React, { useState, useEffect, useRef } from 'react';
import { 
  Download, Upload, FileSpreadsheet, LayoutDashboard, Layers, 
  Save, UserX, CheckSquare, ClipboardList, AlertCircle, FileWarning, 
  Clock, Megaphone, Store, UserCheck, ClipboardCheck, Copy, Image, BookOpen, ArrowLeft, Info
} from 'lucide-react';
import * as XLSX from 'xlsx';
import html2canvas from 'html2canvas';
import { HotTable } from '@handsontable/react';
import 'handsontable/dist/handsontable.full.min.css';
import Handsontable from 'handsontable';

const App = () => {
  // ควบคุมหน้าจอหลัก: 'home', 'menu1', 'menu2', 'menu3'
  const [currentScreen, setCurrentScreen] = useState('home');

  // =========================================================
  // STATE & LOGIC: MENU 1
  // =========================================================
  const menu1InputRef = useRef(null);
  const [parsedData, setParsedData] = useState([]);
  const [districts, setDistricts] = useState([]);
  const [departments, setDepartments] = useState([]);
  const [stats, setStats] = useState({ total: 0, passed: 0, studying: 0, notStarted: 0, finalPassed: 0 });
  const [departmentSummary, setDepartmentSummary] = useState({});
  const [branchSummary, setBranchSummary] = useState({});
  const [globalTracking, setGlobalTracking] = useState({ failed: [], waiting: [], missing: [] });
  const [viewMode, setViewMode] = useState('input');
  const [activeTab, setActiveTab] = useState('overview');

  const emptyGrid20x10 = Array.from({ length: 20 }, () => Array(11).fill(''));

  const isStudentPassed = (item) => {
    return item.studyStatus.includes('สอบผ่าน') && item.homeworkStatus.includes('ตรวจผ่าน');
  };

  const getCellColor = (text, type) => {
    if (!text) return 'bg-white';
    
    // สถานะการเรียน: สอบผ่าน (เขียว) / กำลังเรียน (เหลือง) / ยังไม่เริ่มเรียน (แดง)
    if (type === 'study') {
      if (text.includes('สอบผ่าน') || text.includes('100%')) return 'bg-green-100 text-green-800 border-green-300 font-bold';
      if (text.includes('กำลังเรียน')) return 'bg-yellow-100 text-yellow-800 border-yellow-300 font-bold';
      if (text.includes('ยังไม่เริ่ม')) return 'bg-red-500 text-white border-red-600 font-bold shadow-sm';
      return 'bg-gray-100 text-gray-600';
    }
    
    // สถานะการบ้าน: ตรวจผ่าน (เขียว) / ส่งแล้วรอตรวจสอบ (เหลือง) / ยังไม่ส่ง (แดง)
    if (type === 'homework') {
      if (text.includes('ตรวจผ่าน')) return 'bg-green-100 text-green-800 border-green-300 font-bold';
      if (text.includes('รอตรวจสอบ') || text.includes('ส่งแล้ว')) return 'bg-yellow-100 text-yellow-800 border-yellow-300 font-bold';
      if (text.includes('ไม่ผ่าน')) return 'bg-orange-100 text-orange-700 border-orange-300 font-bold'; 
      if (text.includes('ยังไม่ส่ง')) return 'bg-red-500 text-white border-red-600 font-bold shadow-sm'; 
      return 'bg-gray-50 text-gray-500 border-gray-200';
    }
    
    // สถานะสรุปผลภาพรวม
    if (type === 'final') {
      if (text.includes('ผ่าน') && !text.includes('ไม่')) return 'bg-green-500 text-white font-black shadow-sm';
      return 'bg-red-500 text-white font-black shadow-sm';
    }
    return 'bg-white text-slate-700';
  };
  const calculateGroupStats = (items) => {
      return {
        total: items.length,
        studyPassed: items.filter(i => i.studyStatus.includes('สอบผ่าน')).length,
        studyStudying: items.filter(i => i.studyStatus.includes('กำลังเรียน')).length,
        studyNotStarted: items.filter(i => i.studyStatus.includes('ยังไม่เริ่ม') || i.studyStatus === '').length,
        hwPassed: items.filter(i => i.homeworkStatus.includes('ตรวจผ่าน')).length,
        hwWaiting: items.filter(i => i.homeworkStatus.includes('รอตรวจสอบ')).length,
        hwFailed: items.filter(i => i.homeworkStatus.includes('ไม่ผ่าน')).length,
        hwPending: items.filter(i => i.homeworkStatus.includes('ยังไม่ส่ง')).length,
        finalPassed: items.filter(i => i.finalResult.includes('ผ่าน') && !i.finalResult.includes('ไม่')).length,
        finalFailed: items.filter(i => i.finalResult.includes('ไม่ผ่าน')).length,
      };
  };

  const groupDataBy = (items, key) => {
    const groups = items.reduce((acc, item) => {
        const groupValue = item[key] || 'ไม่ระบุ';
        if (!acc[groupValue]) acc[groupValue] = [];
        acc[groupValue].push(item);
        return acc;
    }, {});

    return Object.keys(groups).map(groupName => {
        const groupItems = groups[groupName];
        return {
            name: groupName, ...calculateGroupStats(groupItems),
            districts: [...new Set(groupItems.map(i => i.district))].join(', ')
        };
    }).sort((a, b) => b.total - a.total); 
  };

  const calculateStats = (data) => {
    setStats({
      total: data.length,
      studying: data.filter(i => i.studyStatus.includes('กำลังเรียน')).length,
      notStarted: data.filter(i => i.studyStatus.includes('ยังไม่เริ่ม') || i.studyStatus === '').length,
      passed: data.filter(i => i.studyStatus.includes('สอบผ่าน')).length,
      finalPassed: data.filter(i => i.finalResult.includes('ผ่าน') && !i.finalResult.includes('ไม่')).length,
    });
  };

  const processData = () => {
    const hot = menu1InputRef.current?.hotInstance;
    if (!hot) return;
    
    // ดึงข้อมูลจากตารางและกรองแถวว่างทิ้ง
    const rows = hot.getData().filter(row => row.some(cell => cell !== null && String(cell).trim() !== ''));
    if (rows.length === 0) {
        alert("กรุณาวางข้อมูลลงในตารางก่อนกดประมวลผลครับ");
        return;
    }

    let headerIndex = -1;
    for (let i = 0; i < rows.length; i++) {
        const rowStr = rows[i].join('|');
        if (rowStr.includes("รหัสพนักงาน") && rowStr.includes("ชื่อ")) {
            headerIndex = i;
            break;
        }
    }

    if (headerIndex === -1) {
        alert("❌ ไม่พบหัวตาราง! กรุณาวางข้อมูลให้ติดแถวที่มีคำว่า 'รหัสพนักงาน' และ 'ชื่อ' มาด้วยครับ");
        return;
    }

    const headers = rows[headerIndex].map(h => h ? String(h).trim() : '');
    const dataRows = rows.slice(headerIndex + 1);
    const getIdx = (name) => headers.indexOf(name);

    const processed = dataRows.map(row => {
      const id = row[getIdx("รหัสพนักงาน")] || '';
      if (!id) return null;
      return {
        id: id,
        name: row[getIdx("ชื่อ")] || '',
        surname: row[getIdx("นามสกุล")] || '',
        branchCode: row[getIdx("รหัสสาขา")] || '',
        branchName: row[getIdx("ชื่อสาขา")] || '',
        studyStatus: row[getIdx("เรียน")] || 'ยังไม่เริ่มเรียน',
        homeworkStatus: row[getIdx("ส่งการบ้าน")] || 'ยังไม่ส่ง',
        finalResult: row[getIdx("สรุปผล")] || '-',
        fc: row[getIdx("FC")] || 'ไม่ระบุ',
        district: row[getIdx("เขต")] || 'ไม่ระบุเขต',
        department: row[getIdx("ฝ่าย")] || 'ไม่ระบุฝ่าย'
      };
    }).filter(item => item !== null);

    setParsedData(processed);
    calculateStats(processed);
    
    const uniqueDepts = [...new Set(processed.map(d => d.department))].sort();
    setDepartments(uniqueDepts);
    const uniqueDistricts = [...new Set(processed.map(item => item.district))];
    setDistricts(uniqueDistricts);

    const deptData = {};
    const branchData = {};

    uniqueDepts.forEach(dept => {
        const items = processed.filter(d => d.department === dept);
        
        const fcMap = items.reduce((acc, item) => {
            const fcName = item.fc || 'ไม่ระบุ';
            if (!acc[fcName]) acc[fcName] = [];
            acc[fcName].push(item);
            return acc;
        }, {});

        const fcDetailedList = Object.keys(fcMap).map(fcName => {
            const fcItems = fcMap[fcName];
            const distMap = fcItems.reduce((acc, item) => {
                const distName = item.district || 'ไม่ระบุ';
                if (!acc[distName]) acc[distName] = [];
                acc[distName].push(item);
                return acc;
            }, {});

            const districtsNode = Object.keys(distMap).sort().map(distName => ({
                name: distName, ...calculateGroupStats(distMap[distName])
            }));

            return {
                name: fcName, districts: districtsNode,
                primaryDistrict: districtsNode.length > 0 ? districtsNode[0].name : '', 
                ...calculateGroupStats(fcItems) 
            };
        }).sort((a, b) => a.primaryDistrict.localeCompare(b.primaryDistrict) || a.name.localeCompare(b.name));

        deptData[dept] = { 
            fcDetailedList: fcDetailedList, 
            districtList: groupDataBy(items, 'district'), 
            grandTotal: calculateGroupStats(items) 
        };

        const allTrackingItems = items.filter(i => 
            i.homeworkStatus.includes('ไม่ผ่าน') || 
            i.homeworkStatus.includes('รอตรวจสอบ') || 
            (i.studyStatus.includes('สอบผ่าน') && i.homeworkStatus.includes('ยังไม่ส่ง'))
        );

        if (allTrackingItems.length > 0) {
            const distBranchMap = {};
            allTrackingItems.forEach(item => {
                const dist = item.district || 'ไม่ระบุเขต';
                const branchKey = `${item.branchCode}__${item.branchName}`; 
                
                if (!distBranchMap[dist]) distBranchMap[dist] = {};
                if (!distBranchMap[dist][branchKey]) distBranchMap[dist][branchKey] = 0;
                distBranchMap[dist][branchKey]++;
            });

            const districtSummary = Object.keys(distBranchMap).map(dist => {
                const branches = Object.keys(distBranchMap[dist]).map(bKey => {
                    const [code, name] = bKey.split('__');
                    return { code, name, count: distBranchMap[dist][bKey] };
                }).sort((a, b) => b.count - a.count);

                return { name: dist, totalIssues: branches.reduce((sum, b) => sum + b.count, 0), branches: branches };
            }).sort((a, b) => a.name.localeCompare(b.name));

            branchData[dept] = districtSummary;
        }
    });

    setDepartmentSummary(deptData);
    setBranchSummary(branchData);

    const trackingFailed = processed.filter(i => i.homeworkStatus.includes('ไม่ผ่าน')).sort((a, b) => a.district.localeCompare(b.district));
    const trackingWaiting = processed.filter(i => i.homeworkStatus.includes('รอตรวจสอบ')).sort((a, b) => a.district.localeCompare(b.district));
    const trackingMissing = processed.filter(i => i.studyStatus.includes('สอบผ่าน') && i.homeworkStatus.includes('ยังไม่ส่ง')).sort((a, b) => a.district.localeCompare(b.district));

    setGlobalTracking({ failed: trackingFailed, waiting: trackingWaiting, missing: trackingMissing });
    setViewMode('dashboard');
  };

  const loadDemoDataMenu1 = () => {
    const demoRows = [
        ["รหัสพนักงาน", "ชื่อ", "นามสกุล", "รหัสสาขา", "ชื่อสาขา", "เรียน", "ส่งการบ้าน", "สรุปผล", "FC", "เขต", "ฝ่าย"],
        ["7695046", "ยามีละห์", "อาแว", "5038", "ประชานุเคราะห์ 2", "กำลังเรียน", "ยังไม่ส่ง", "ไม่ผ่าน", "สิทธิพร มณีสิงห์", "อานิสา ไชยสาลี", "นันทิยา นวลมะโน"],
        ["1194034", "รุสลัน", "คาโอะ", "11940", "บ้านพารา", "ยังไม่เริ่มเรียน", "ยังไม่ส่ง", "ไม่ผ่าน", "จรุง พลเดช", "สันติ เกื้อเกตุ", "นันทิยา นวลมะโน"],
        ["1194036", "ณัฐธีรา", "เอมณี", "11940", "บ้านพารา", "สอบผ่าน", "รอตรวจสอบ", "ไม่ผ่าน", "จรุง พลเดช", "สันติ เกื้อเกตุ", "นันทิยา นวลมะโน"],
        ["7506467", "เรไร", "นวลศรี", "22551", "บางม่าเหลา", "สอบผ่าน", "ตรวจผ่าน", "ผ่าน", "จรุง พลเดช", "สันติ เกื้อเกตุ", "นันทิยา นวลมะโน"],
        ["", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", ""]
    ];
    if(menu1InputRef.current) {
        menu1InputRef.current.hotInstance.loadData(demoRows);
    }
  };

  // =========================================================
  // STATE & LOGIC: MENU 2
  // =========================================================
  const menu2InputRef = useRef(null);
  const [menu2Grid, setMenu2Grid] = useState([]); 
  const [menu2ParsedData, setMenu2ParsedData] = useState([]);
  const [menu2Groups, setMenu2Groups] = useState({});
  const [menu2HeaderInfo, setMenu2HeaderInfo] = useState({ course: '', generationInfo: '', location: '' });
  const [menu2CopyText, setMenu2CopyText] = useState('');

  // 🌟 เทมเพลตตัวอย่างตรงตามที่ส่งมา เพื่อให้ผู้ใช้วางข้อมูลได้ถูกแพทเทิร์น
  const menu2DemoTemplate = [
    ["การบริการลูกค้าชาวต่างชาติ (ภาษาจีน)", "", "", "", "", "", "", "", "", "", "", ""],
    ["10-11 มิถุนายน 2569 (2วัน)   ฝ่าย 5,8", "", "", "", "", "", "", "", "", "", "", ""],
    ["ณ ศูนย์ฝึกอบรมภูเก็ต บางชีเหล้า", "", "", "", "", "", "", "", "", "", "", ""],
    ["ARUNNINGID", "EMP_NO", "FNAME", "LNAME", "MPOSITION", "MSTORE_ID", "MSTORE_NAME", "OPT1", "OPT2", "OPT3", "Process", "หมายเหตุ"],
    ["", "", "", "", "", "", "", "", "", "", "", ""],
    ...Array.from({ length: 15 }, () => Array(12).fill(''))
  ];

  const processMenu2DataClick = () => {
    const hot = menu2InputRef.current?.hotInstance;
    if (!hot) return;

    const rows = hot.getData().filter(row => row.some(cell => cell !== null && String(cell).trim() !== ''));
    if (rows.length < 2) {
        alert("กรุณาวางข้อมูลลงในตารางก่อนกดประมวลผลครับ");
        return;
    }

    setMenu2Grid(rows);
    
    // หาบรรทัดที่เป็น Header (เช่น EMP_NO, FNAME)
    let headerRowIndex = -1;
    for (let i = 0; i < rows.length; i++) {
        const rowStr = rows[i].join('').toUpperCase();
        if (rowStr.includes('EMP_NO') || rowStr.includes('OPT3') || rowStr.includes('ARUNNINGID') || rowStr.includes('FNAME')) {
            headerRowIndex = i;
            break;
        }
    }
    
    if (headerRowIndex === -1) {
        alert("❌ ไม่พบชื่อคอลัมน์ภาษาอังกฤษ (เช่น EMP_NO, FNAME, OPT3) กรุณาตรวจสอบข้อมูลที่วางใหม่ครับ");
        return;
    }

    let text1 = '', text2 = '', text3 = '';

    // รองรับกรณีที่ข้อมูลอยู่ในเซลล์ A1 เซลล์เดียว (จากการผสานเซลล์แล้วกด Alt+Enter ใน Excel)
    let cellA1 = rows[0] && rows[0][0] ? String(rows[0][0]) : '';
    let splitA1 = cellA1.split('\n').map(s => s.trim()).filter(s => s !== '');

    if (splitA1.length >= 3) {
        text1 = splitA1[0];
        text2 = splitA1[1];
        text3 = splitA1[2];
    } else if (headerRowIndex >= 1) {
        // กรณีข้อมูลเรียงตามบรรทัดปกติ (บรรทัด 1, บรรทัด 2, บรรทัด 3)
        if (rows[0] && rows[0][1] && String(rows[0][1]).trim() !== '') {
            text1 = rows[0][0] || ''; text2 = rows[0][1] || ''; text3 = rows[0][2] || '';
        } else {
            text1 = rows[0] ? rows[0][0] || '' : ''; 
            text2 = rows[1] ? rows[1][0] || '' : ''; 
            text3 = rows[2] ? rows[2][0] || '' : '';
        }
    }

    // 🌟 โลจิกดึงข้อมูลแบบตรงไปตรงมา (เหมือนต้นฉบับ)
    const courseName = String(text1).trim() || 'ชื่อหลักสูตร (ไม่มีข้อมูล)';
    
    let rawDateDept = String(text2).trim();
    let dateExtracted = rawDateDept;
    let deptsExtracted = 'ไม่ระบุ';

    // ลบคำว่า "วันที่ " นำหน้าออกถ้ามีเผลอติดมา
    dateExtracted = dateExtracted.replace(/^วันที่\s*/, '').trim();

    // หาคำว่า "ฝ่าย" เพื่อแยกวันที่ กับ ฝ่าย ออกจากกัน
    const deptIndex = dateExtracted.indexOf('ฝ่าย');
    if (deptIndex !== -1) {
        deptsExtracted = dateExtracted.substring(deptIndex + 4).trim(); // เอาหลังคำว่าฝ่าย
        dateExtracted = dateExtracted.substring(0, deptIndex).trim();   // เอาก่อนคำว่าฝ่าย
    }

    // สถานที่ (ตัดคำว่า ณ ออกให้สวยงาม)
    let locationText = String(text3).replace(/^ณ\s*/, '').trim() || 'สถานที่...';

    setMenu2HeaderInfo({ course: courseName, generationInfo: `วันที่ ${dateExtracted}`, location: locationText });
    
    // ตั้งข้อความไลน์
    setMenu2CopyText(`✅ ยืนยันรายชื่อเข้ารับการอบรม\n📌 หลักสูตร: ${courseName}\n📅 วันที่: วันที่ ${dateExtracted}\n⏰ เวลา: 08:30 - 16:00 น.\n📍 สถานที่: ${locationText}\n👥 ฝ่ายที่เข้าร่วม: ฝ่าย ${deptsExtracted}`);

    if (headerRowIndex >= rows.length - 1) return; 
    
    // อ่านข้อมูลพนักงานด้านล่าง
    const headers = rows[headerRowIndex].map(h => h ? String(h).trim() : '');
    const dataRows = rows.slice(headerRowIndex + 1).filter(r => r && r[0] && String(r[0]).trim() !== '');

    const parsedList = dataRows.map(row => {
        let obj = {};
        headers.forEach((h, i) => { if (h) obj[h] = row[i] ? String(row[i]).trim() : ''; });
        return obj;
    });

    // จัดกลุ่มตาม OPT3
    const groups = {};
    parsedList.forEach(item => {
        const opt3 = item['OPT3'] || 'ไม่มีกลุ่ม';
        if (!groups[opt3]) groups[opt3] = [];
        groups[opt3].push(item);
    });

    Object.keys(groups).forEach(key => {
        groups[key].sort((a, b) => {
            const cmp2 = String(a['OPT2'] || '').trim().localeCompare(String(b['OPT2'] || '').trim(), 'th', { numeric: true });
            if (cmp2 !== 0) return cmp2; 
            return String(a['OPT1'] || '').trim().localeCompare(String(b['OPT1'] || '').trim(), 'th', { numeric: true }); 
        });
    });

    setMenu2ParsedData(parsedList);
    setMenu2Groups(groups);
  };

  const copyToClipboard = () => {
      navigator.clipboard.writeText(menu2CopyText).then(() => alert("คัดลอกข้อความเรียบร้อยแล้ว!")).catch(err => console.error('Failed to copy: ', err));
  };

  const downloadMenu2AllImages = async () => {
      const keys = Object.keys(menu2Groups).sort();
      for (let i = 0; i < keys.length; i++) {
          const opt3 = keys[i];
          const elementId = `confirm-report-${i}`;
          const safeFileName = `คอนเฟิร์มรายชื่อ_${opt3.replace(/[\/\\]/g, '-')}`;
          if (document.getElementById(elementId)) {
              await handleDownloadImage(elementId, safeFileName);
              await new Promise(r => setTimeout(r, 800));
          }
      }
  };

  // =========================================================
  // STATE & LOGIC: MENU 3
  // =========================================================
  const [menu3Data, setMenu3Data] = useState(null);
  const [menu3CourseCols, setMenu3CourseCols] = useState([]);
  const [menu3FileName, setMenu3FileName] = useState('');
  const hotRef = useRef(null);
  const hotContainerRef = useRef(null);

  useEffect(() => {
    if (currentScreen === 'menu3' && menu3Data && hotContainerRef.current) {
        if (hotRef.current) {
            hotRef.current.destroy();
            hotRef.current = null;
        }

        const hotData = menu3Data.rows.map(row => {
            return menu3Data.headers.map(h => row[h] || "");
        });

        const calculateWidth = (cols) => {
            let w = 50; 
            cols.forEach(h => { w += (h === 'department_name' ? 240 : 150); });
            return w;
        };

        let exactWidth = calculateWidth(menu3Data.headers);
        hotContainerRef.current.style.width = `${exactWidth}px`; 

        const setCellColor = (hotInstance, selection, color) => {
            const [startRow, startCol, endRow, endCol] = selection[0];
            for (let r = Math.min(startRow, endRow); r <= Math.max(startRow, endRow); r++) {
                for (let c = Math.min(startCol, endCol); c <= Math.max(startCol, endCol); c++) {
                    hotInstance.setCellMeta(r, c, 'customBgColor', color);
                }
            }
            hotInstance.render();
        };

        hotRef.current = new Handsontable(hotContainerRef.current, {
            data: hotData,
            colHeaders: menu3Data.headers,
            rowHeaders: true,
            width: exactWidth,
            height: 'auto',
            renderAllRows: true,
            viewportColumnRenderingOffset: 1000,
            manualColumnResize: true,
            manualRowResize: true,
            filters: true,
            dropdownMenu: true,
            hiddenColumns: { indicators: true },
            licenseKey: 'non-commercial-and-evaluation',
            contextMenu: {
                items: {
                    "row_above": { name: 'แทรกแถวด้านบน' },
                    "row_below": { name: 'แทรกแถวด้านล่าง' },
                    "remove_row": { name: 'ลบแถว' },
                    "hsep1": "---------",
                    "col_left": { name: 'แทรกคอลัมน์ด้านซ้าย' },
                    "col_right": { name: 'แทรกคอลัมน์ด้านขวา' },
                    "remove_col": { name: 'ลบคอลัมน์' },
                    "hsep2": "---------",
                    "hidden_columns_hide": { name: 'ซ่อนคอลัมน์นี้' },
                    "hidden_columns_show": { name: 'แสดงคอลัมน์ที่ซ่อนอยู่' },
                    "hsep3": "---------",
                    "color_bg": {
                        name: '🎨 ใส่สีไฮไลท์เซลล์',
                        submenu: {
                            items: [
                                { key: 'color_bg:red', name: '🔴 สีแดง', callback: function(key, selection) { setCellColor(this, selection, '#fca5a5'); } },
                                { key: 'color_bg:green', name: '🟢 สีเขียว', callback: function(key, selection) { setCellColor(this, selection, '#bbf7d0'); } },
                                { key: 'color_bg:yellow', name: '🟡 สีเหลือง', callback: function(key, selection) { setCellColor(this, selection, '#fef08a'); } },
                                { key: 'color_bg:blue', name: '🔵 สีฟ้า', callback: function(key, selection) { setCellColor(this, selection, '#bfdbfe'); } },
                                { key: 'color_bg:clear', name: '⚪ ล้างสีออก', callback: function(key, selection) { setCellColor(this, selection, null); } }
                            ]
                        }
                    },
                    "hsep4": "---------",
                    "undo": { name: 'ย้อนกลับ (Undo)' },
                    "redo": { name: 'ทำซ้ำ (Redo)' }
                }
            },
            colWidths: function(index) {
                if (menu3Data.headers[index] === 'department_name') return 240;
                return 150; 
            },
            afterColumnResize: function() {
                if (!this) return;
                let w = 50;
                for(let i=0; i<this.countCols(); i++) w += this.getColWidth(i) || 150;
                hotContainerRef.current.style.width = `${w}px`;
                this.updateSettings({ width: w });
            },
            cells: function(row, col, prop) {
                const cellProperties = {};
                const headerName = menu3Data.headers[col];
                
                cellProperties.renderer = function(instance, td, row, col, prop, value, cellProperties) {
                    Handsontable.renderers.TextRenderer.apply(this, arguments);
                    td.style.verticalAlign = 'middle';

                    if (menu3CourseCols.includes(headerName)) {
                        td.style.fontWeight = 'bold';
                        td.style.textAlign = 'center';
                        if (value === 'ยังไม่เริ่ม') { td.style.backgroundColor = '#ef4444'; td.style.color = 'white'; } 
                        else if (value === 'กำลังเรียน') { td.style.backgroundColor = '#fde047'; td.style.color = 'black'; } 
                        else if (value === 'เสร็จสมบูรณ์') { td.style.backgroundColor = '#4ade80'; td.style.color = 'black'; } 
                        else if (value === 'ไม่ต้องเรียน') { td.style.backgroundColor = '#9ca3af'; td.style.color = 'white'; } 
                        else if (value) { td.style.backgroundColor = '#f3f4f6'; td.style.color = '#1f2937'; }
                    } 
                    else if (headerName === "department_name") {
                        td.style.whiteSpace = 'normal';
                        td.style.wordBreak = 'break-word';
                        td.style.padding = '8px';
                    } 
                    
                    if (cellProperties.customBgColor) {
                        td.style.backgroundColor = cellProperties.customBgColor;
                        td.style.color = '#000000'; 
                    }
                };
                return cellProperties;
            }
        });
    }
  }, [currentScreen, menu3Data, menu3CourseCols]);

  const handleMenu3FileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setMenu3FileName(file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        let targetRawRows = null;
        for (let i = 0; i < workbook.SheetNames.length; i++) {
            const worksheet = workbook.Sheets[workbook.SheetNames[i]];
            const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
            if (rawRows.length > 2) {
                let found = false;
                for (let r = 0; r < 4; r++) {
                    if (rawRows[r] && rawRows[r].some(cell => String(cell).trim() === "Learning Status")) {
                        found = true; break;
                    }
                }
                if (found) { targetRawRows = rawRows; break; }
            }
        }
        if (!targetRawRows) {
            alert(`ไม่พบคอลัมน์ "Learning Status" ใน 4 บรรทัดแรกของไฟล์นี้เลย กรุณาตรวจสอบไฟล์อีกครั้ง`);
            return;
        }
        processMenu3Data(targetRawRows);
    };
    reader.readAsArrayBuffer(file);
  };

  const processMenu3Data = (rawRows) => {
      if (rawRows.length < 2) return; 

      let courseNamesRow = rawRows[0] ? [...rawRows[0]] : [];
      let lastCourse = "";
      for (let i = 0; i < courseNamesRow.length; i++) {
          if (courseNamesRow[i] && String(courseNamesRow[i]).trim() !== "") lastCourse = String(courseNamesRow[i]).trim();
          else if (lastCourse !== "") courseNamesRow[i] = lastCourse;
      }

      const personalInfoHeaders = [ "Username", "First Name", "Last Name", "store_id", "department_name", "OPT_1", "OPT_2", "OPT_3" ];
      const finalHeaders = [];
      const headerMapping = []; 
      const courseColsTracker = [];

      const maxCols = Math.max(rawRows[0]?.length || 0, rawRows[1]?.length || 0, rawRows[2]?.length || 0, rawRows[3]?.length || 0);

      for (let c = 0; c < maxCols; c++) {
          let colValues = [];
          for(let r = 0; r < 4; r++) if (rawRows[r] && rawRows[r][c]) colValues.push(String(rawRows[r][c]).trim());

          let isPersonalInfo = false;
          for (let pHeader of personalInfoHeaders) {
              if (colValues.includes(pHeader)) {
                  if (!finalHeaders.includes(pHeader)) {
                      finalHeaders.push(pHeader);
                      headerMapping.push({ colIndex: c, type: 'info', name: pHeader });
                  }
                  isPersonalInfo = true;
                  break;
              }
          }

          if (isPersonalInfo) continue;

          if (colValues.includes("Learning Status")) {
              let courseName = courseNamesRow[c] || `หลักสูตรที่ ${courseColsTracker.length + 1}`;
              finalHeaders.push(courseName);
              headerMapping.push({ colIndex: c, type: 'course', name: courseName });
              courseColsTracker.push(courseName);
          }
      }
      
      setMenu3CourseCols(courseColsTracker);
      finalHeaders.push("หมายเหตุ");

      let dataStartIndex = 3; 
      for(let r = 0; r < 4; r++) if (rawRows[r] && rawRows[r].some(cell => String(cell).trim() === "Learning Status")) dataStartIndex = r + 1;

      const processedData = [];
      for (let i = dataStartIndex; i < rawRows.length; i++) {
          const row = rawRows[i];
          if (!row || row.length === 0 || row.join('').trim() === '') continue;

          let rowObj = {};
          let hasData = false;

          headerMapping.forEach(mapping => {
              let val = row[mapping.colIndex] ? String(row[mapping.colIndex]).trim() : "";
              if (val !== "") hasData = true; 
              if (mapping.type === 'course') {
                  if (val === "Not start" || val === "ยังไม่เริ่ม") val = "ยังไม่เริ่ม";
                  else if (val === "In progress" || val === "กำลังเรียน") val = "กำลังเรียน";
                  else if (val === "Completed" || val === "เสร็จสมบูรณ์") val = "เสร็จสมบูรณ์";
                  else if (val === "-" || val === "") val = "ไม่ต้องเรียน";
              }
              rowObj[mapping.name] = val;
          });

          if (hasData && (rowObj["Username"] || rowObj["First Name"])) {
              rowObj["หมายเหตุ"] = "";
              processedData.push(rowObj);
          }
      }

      processedData.sort((a, b) => {
          const cmp3 = String(a['OPT_3'] || '').localeCompare(String(b['OPT_3'] || ''), 'th', { numeric: true });
          if (cmp3 !== 0) return cmp3;
          const cmp2 = String(a['OPT_2'] || '').localeCompare(String(b['OPT_2'] || ''), 'th', { numeric: true });
          if (cmp2 !== 0) return cmp2;
          return String(a['OPT_1'] || '').localeCompare(String(b['OPT_1'] || ''), 'th', { numeric: true });
      });

      setMenu3Data({ headers: finalHeaders, rows: processedData });
  };

  // =========================================================
  // GLOBAL FUNCTIONS (DOWNLOAD)
  // =========================================================
  const handleDownloadImage = async (elementId, fileName) => {
    const element = document.getElementById(elementId);
    if (!element) {
        alert(`ไม่พบตารางข้อมูลสำหรับการดาวน์โหลด (ID: ${elementId})`);
        return;
    }

    if (currentScreen !== 'menu3') {
        const inputs = element.querySelectorAll('input, textarea');
        inputs.forEach(input => {
            if (input.tagName === 'INPUT' && (input.type === 'text' || input.type === 'number')) {
                input.setAttribute('value', input.value);
            } else if (input.tagName === 'TEXTAREA') {
                input.textContent = input.value;
            }
        });
    }

    const OriginalImage = window.Image;
    window.Image = function(w, h) {
        const img = document.createElement('img');
        if (w !== undefined) img.width = w;
        if (h !== undefined) img.height = h;
        return img;
    };

    try {
        await new Promise(resolve => setTimeout(resolve, 100));
        let canvas;
        const config = { 
            scale: 3, 
            backgroundColor: '#ffffff', 
            logging: false, 
            useCORS: true,
            width: element.scrollWidth,
            height: element.scrollHeight,
            windowWidth: element.scrollWidth,
            windowHeight: element.scrollHeight
        };

        try {
            canvas = await html2canvas(element, config);
        } catch (highResErr) {
            console.warn("High res failed, trying normal...", highResErr);
            config.scale = 2;
            canvas = await html2canvas(element, config);
        }

        if (!canvas) throw new Error("ไม่สามารถสร้าง Canvas ได้");

        const link = document.createElement('a');
        link.download = `${fileName}.png`;
        link.href = canvas.toDataURL("image/png");
        link.click();
    } catch (err) {
        console.error("Error generating image:", err);
        alert(`เกิดข้อผิดพลาดในการสร้างรูปภาพ: ${err.message}`);
    } finally {
        window.Image = OriginalImage;
    }
  };

  const handleDownloadAllTracking = async () => {
    const trackingFiles = [
        { id: 'tracking-report-failed', name: 'ติดตาม_ต้องแก้ไข_ไม่ผ่าน' },
        { id: 'tracking-report-waiting', name: 'ติดตาม_รอตรวจสอบ' },
        { id: 'tracking-report-missing', name: 'ติดตาม_เรียนจบ_ค้างส่ง' }
    ];
    for (const file of trackingFiles) {
        if (document.getElementById(file.id)) {
            await handleDownloadImage(file.id, file.name);
            await new Promise(r => setTimeout(r, 800));
        }
    }
  };

  const handleDownloadBatch = async (items, idPrefix, namePrefix) => {
    for (let i = 0; i < items.length; i++) {
       const item = items[i];
       let elementId, fileName;
       
       if (idPrefix.startsWith('summary-')) {
            elementId = `${idPrefix}-${i}`;
            fileName = `${namePrefix}_${item}`;
       } else if (typeof item === 'string') { 
            const districtData = parsedData.filter(d => d.district === item);
            const dept = districtData[0]?.department || 'ไม่ระบุ';
            elementId = `${idPrefix}-${item}`;
           fileName = `${namePrefix}_ฝ่าย${dept}_เขต${item}`;
       } else {
            elementId = `${idPrefix}-${i}`;
            fileName = `${namePrefix}_${item}`;
       }
       
       if (document.getElementById(elementId)) {
          await handleDownloadImage(elementId, fileName);
          await new Promise(r => setTimeout(r, 800));
       }
    }
  };

  // =========================================================
  // UI SUB-COMPONENTS
  // =========================================================
  const StatCard = ({ title, value, icon, color }) => (
    <div className="bg-white p-6 rounded-2xl shadow-md border border-slate-100 hover:shadow-xl transition-shadow flex items-center justify-between">
      <div>
        <h3 className="text-slate-500 font-bold mb-1 text-sm uppercase tracking-wider">{title}</h3>
        <span className="text-4xl font-black text-slate-800">{value}</span>
      </div>
      <div className={`p-4 rounded-xl ${color} shadow-inner`}>{icon}</div>
    </div>
  );

  const TabButton = ({ active, onClick, icon, label, isDanger }) => (
      <button onClick={onClick} className={`px-5 py-4 text-sm font-bold flex items-center space-x-2 whitespace-nowrap transition-all border-b-4 ${active ? (isDanger ? 'bg-white text-red-600 border-red-600 shadow-md' : 'bg-white text-blue-700 border-blue-600 shadow-md') : (isDanger ? 'text-slate-400 hover:text-red-500 hover:bg-slate-100 border-transparent' : 'text-slate-400 hover:text-slate-700 hover:bg-slate-100 border-transparent')}`}>
          {icon} <span>{label}</span>
      </button>
  );

  const TrackingCard = ({ title, count, color, icon: Icon, onDownload, children }) => {
      const colorClasses = color === 'red' || color === 'red-dark' ? 'bg-gradient-to-r from-red-600 to-rose-500 hover:from-red-700 hover:to-rose-600 text-white' : 'bg-gradient-to-r from-yellow-500 to-orange-400 hover:from-yellow-600 hover:to-orange-500 text-white';
      const textClasses = color === 'yellow' ? 'text-yellow-700' : 'text-red-700';
      const borderClasses = color === 'yellow' ? 'border-yellow-200' : 'border-red-200';
      
      return (
          <div className={`bg-white rounded-2xl p-6 shadow-lg border ${borderClasses}`}>
             <div className="flex justify-between items-center mb-6">
                  <div className={`flex items-center space-x-3 ${textClasses}`}>
                      <div className={`p-3 rounded-full bg-opacity-20 ${color === 'yellow' ? 'bg-yellow-500' : 'bg-red-500'}`}>
                        <Icon className="w-6 h-6" />
                      </div>
                      <h3 className="text-2xl font-black">{title} ({count} คน)</h3>
                  </div>
                  <button onClick={onDownload} disabled={count === 0} className={`flex items-center space-x-2 px-6 py-3 rounded-xl text-sm font-bold shadow-md transition-all disabled:opacity-50 hover:-translate-y-0.5 ${colorClasses}`}>
                      <Download className="h-5 w-5" /> <span>บันทึกรูปภาพ</span>
                  </button>
             </div>
             <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-2">{children}</div>
          </div>
      );
  };

  const TrackingHeader = ({ title, subtitle, color, icon: Icon }) => {
      let bgClass = "from-slate-700 to-slate-900"; let textClass = "text-slate-800"; let borderClass = "border-slate-200";
      if (color === 'red') { bgClass = "from-red-600 to-rose-700"; textClass = "text-red-800"; borderClass="border-red-200"; }
      else if (color === 'yellow') { bgClass = "from-yellow-500 to-orange-500"; textClass = "text-yellow-800"; borderClass="border-yellow-200"; }
      else if (color === 'red-dark') { bgClass = "from-red-800 to-rose-900"; textClass = "text-red-900"; borderClass="border-red-300"; }
      else if (color === 'green') { bgClass = "from-emerald-500 to-green-700"; textClass = "text-emerald-800"; borderClass="border-green-200"; }

      return (
           <div className={`mb-8 border-b-4 ${borderClass} pb-6 flex justify-between items-end`}>
              <div>
                  <h2 className={`text-4xl font-black text-white bg-gradient-to-r ${bgClass} px-6 py-3 rounded-2xl inline-block shadow-lg`}>{title}</h2>
                  <div className={`mt-5 text-xl font-bold ${textClass} flex items-center bg-white/50 backdrop-blur px-4 py-2 rounded-lg`}><Icon className="w-6 h-6 mr-3" /> {subtitle}</div>
              </div>
              <div className="text-right bg-slate-50 px-6 py-3 rounded-2xl border border-slate-200 shadow-sm">
                  <p className="text-slate-500 font-medium text-sm mb-1">ข้อมูล ณ วันที่</p>
                  <p className="text-2xl font-black text-slate-800">{new Date().toLocaleDateString('th-TH')}</p>
              </div>
           </div>
      );
  };

  const TrackingTable = ({ data, theme, getCellColor }) => {
      let headerColor = "bg-slate-700"; let borderColor = "border-slate-300";
      if (theme === 'red') { headerColor = "bg-red-700"; borderColor = "border-red-300"; }
      else if (theme === 'yellow') { headerColor = "bg-yellow-600"; borderColor = "border-yellow-300"; }
      else if (theme === 'red-dark') { headerColor = "bg-red-900"; borderColor = "border-red-400"; }
      else if (theme === 'green') { headerColor = "bg-emerald-700"; borderColor = "border-emerald-300"; }

      if (data.length === 0) return <div className="text-center py-16 text-slate-400 font-bold text-xl">🎉 ไม่พบข้อมูลที่ต้องติดตาม</div>;

      return (
          <table className="w-full text-sm border-collapse border-2 border-slate-300 font-sans table-fixed bg-white shadow-sm rounded-lg overflow-hidden mb-4">
              <thead>
                  <tr className={`${headerColor} text-white text-center shadow-sm`}>
                      <th className={`border border-slate-300 px-3 py-4 w-12 font-bold`}>ลำดับ</th>
                      <th className={`border border-slate-300 px-3 py-4 text-left w-48 font-bold`}>ชื่อ - นามสกุล</th>
                      <th className={`border border-slate-300 px-3 py-4 text-left w-40 font-bold`}>สาขา</th>
                      <th className={`border border-slate-300 px-3 py-4 w-32 font-bold`}>เขต</th>
                      <th className={`border border-slate-300 px-3 py-4 w-32 font-bold`}>ฝ่าย</th>
                      <th className={`border border-slate-300 px-3 py-4 w-32 font-bold`}>สถานะการเรียน</th>
                      <th className={`border border-slate-300 px-3 py-4 w-32 font-bold`}>สถานะการบ้าน</th>
                      <th className={`border border-slate-300 px-3 py-4 w-40 font-bold`}>FC ผู้ดูแล</th>
                  </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                  {data.map((student, sIdx) => (
                      <tr key={sIdx} className="text-slate-800 hover:bg-slate-50 transition-colors">
                          <td className="border border-slate-300 px-3 py-3 text-center text-slate-500 font-medium">{sIdx + 1}</td>
                          <td className="border border-slate-300 px-3 py-3 font-bold text-left">{student.name} {student.surname}</td>
                          <td className="border border-slate-300 px-3 py-3 text-left truncate">{student.branchName}</td>
                          <td className="border border-slate-300 px-3 py-3 text-center text-indigo-700 font-bold">{student.district}</td>
                          <td className="border border-slate-300 px-3 py-3 text-center text-slate-600">{student.department}</td>
                          <td className="border border-slate-300 px-3 py-3 text-center"><span className={`inline-block px-3 py-1 rounded-md text-xs border ${getCellColor(student.studyStatus, 'study')}`}>{student.studyStatus}</span></td>
                          <td className="border border-slate-300 px-3 py-3 text-center"><span className={`inline-block px-3 py-1 rounded-md text-xs border ${getCellColor(student.homeworkStatus, 'homework')}`}>{student.homeworkStatus}</span></td>
                          <td className="border border-slate-300 px-3 py-3 text-center text-slate-500 text-xs font-medium">{student.fc}</td>
                      </tr>
                  ))}
              </tbody>
          </table>
      );
  };

  const DistrictReportTable = ({ district, department, data, isCompletedReport }) => {
      const reportId = isCompletedReport ? `report-completed-${district}` : `report-${district}`;
      const title = isCompletedReport ? `รายงานรายชื่อผู้ผ่านการอบรม (ครบถ้วน)` : `รายงานติดตามการอบรม (เฉพาะผู้ที่ยังไม่ผ่าน)`;
      const headerColor = isCompletedReport ? "bg-gradient-to-r from-emerald-600 to-green-500" : "bg-gradient-to-r from-blue-800 to-indigo-700";
      const subHeaderColor = isCompletedReport ? "bg-emerald-50" : "bg-blue-50";
      const subHeaderTextColor = isCompletedReport ? "text-emerald-900" : "text-blue-900";
      const fileName = isCompletedReport ? `รายงานผู้ผ่าน_${district}` : `รายงานติดตาม_${district}`;

      const fcGroups = data.reduce((acc, item) => {
          const fc = item.fc || 'ไม่ระบุ FC';
          if (!acc[fc]) acc[fc] = [];
          acc[fc].push(item);
          return acc;
      }, {});

      return (
          <div className="bg-white p-6 rounded-2xl shadow-lg border border-slate-200">
            <div className="flex justify-between items-center mb-6">
               <span className="font-black text-2xl text-slate-800 border-l-4 border-indigo-500 pl-4">เขต: {district} <span className="text-slate-500 text-lg">{isCompletedReport ? '(ทำเนียบคนเก่ง)' : '(รอติดตาม)'}</span></span>
               <button onClick={() => handleDownloadImage(reportId, fileName)} className={`flex items-center space-x-2 text-white px-6 py-3 rounded-xl text-sm font-bold shadow-md hover:-translate-y-0.5 transition-all ${isCompletedReport ? 'bg-emerald-600 hover:bg-emerald-700' : 'bg-blue-600 hover:bg-blue-700'}`}>
                 <Download className="h-5 w-5" /> <span>บันทึกเป็นรูปภาพ</span>
               </button>
            </div>
            <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-4">
                <div className="p-10 bg-white border border-slate-200 shadow-sm rounded-xl mx-auto" id={reportId} style={{ minWidth: '1200px', width: '1200px' }}>
                  <div className="mb-8">
                      <div className="flex gap-6 mb-6 items-stretch">
                          <div className={`w-1/3 text-white p-6 rounded-2xl shadow-lg flex flex-col justify-center relative overflow-hidden ${headerColor}`}>
                              <div className="absolute -right-10 -top-10 opacity-20"><Layers className="w-40 h-40" /></div>
                              <div className="text-sm opacity-80 font-bold mb-2 tracking-widest uppercase relative z-10">สังกัดฝ่าย</div>
                              <div className="text-3xl font-black break-words relative z-10">{department}</div>
                          </div>
                          <div className={`w-2/3 bg-white p-6 rounded-2xl border-2 shadow-lg flex flex-col justify-center ${isCompletedReport ? 'border-emerald-500 text-emerald-900' : 'border-indigo-500 text-indigo-900'}`}>
                              <div className="text-sm text-slate-400 font-black mb-2 tracking-widest uppercase">พื้นที่เขตรับผิดชอบ</div>
                              <div className="text-5xl font-black break-words leading-tight bg-clip-text text-transparent bg-gradient-to-r from-slate-800 to-slate-500">{district}</div>
                          </div>
                      </div>
                      <div className="flex justify-between items-end border-b-4 border-slate-200 pb-4">
                          <h2 className="text-3xl font-black text-slate-800 flex items-center">
                              {isCompletedReport ? <CheckSquare className="w-8 h-8 mr-3 text-emerald-500"/> : <AlertCircle className="w-8 h-8 mr-3 text-rose-500"/>} 
                              {title}
                          </h2>
                          <div className="text-right bg-slate-100 px-5 py-2 rounded-xl">
                              <span className="text-slate-500 text-sm mr-3 font-bold">อัปเดตล่าสุด:</span>
                              <span className="font-black text-xl text-slate-800">{new Date().toLocaleDateString('th-TH')}</span>
                          </div>
                      </div>
                  </div>
                  
                  {Object.keys(fcGroups).length === 0 ? (
                      <div className="text-center py-16 text-slate-400 text-2xl font-bold border-2 border-dashed border-slate-200 rounded-2xl bg-slate-50">
                         {isCompletedReport ? "ยังไม่มีผู้ที่ผ่านการอบรมในเขตนี้" : "🎉 เยี่ยมมาก! ไม่มีรายการที่ต้องติดตาม (ทุกคนผ่านหมดแล้ว)"}
                      </div>
                  ) : (
                      <table className="w-full text-sm border-collapse border-2 border-slate-300 font-sans table-fixed">
                        <thead>
                          <tr className="bg-slate-800 text-white text-center shadow-sm">
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '12%' }}>รหัสพนักงาน</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '23%' }}>ชื่อ-นามสกุล</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '10%' }}>รหัสสาขา</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '20%' }}>ชื่อสาขา</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '15%' }}>สถานะเรียน</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '10%' }}>สถานะการบ้าน</th>
                            <th className="border border-slate-400 px-3 py-4 font-bold" style={{ width: '10%' }}>สรุปผล</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200 bg-white">
                          {Object.keys(fcGroups).sort().map((fcName, fcIdx) => (
                            <React.Fragment key={fcIdx}>
                                <tr className={`${subHeaderColor} font-black ${subHeaderTextColor} text-left border-y-2 border-slate-300`}>
                                    <td colSpan="7" className="px-5 py-3 text-lg">
                                        <div className="flex items-center">
                                            <UserCheck className="w-5 h-5 mr-2 opacity-70"/>
                                            FC ผู้ดูแล: {fcName} 
                                            <span className="text-sm font-bold bg-white px-3 py-1 rounded-full ml-4 shadow-sm text-slate-600 border border-slate-200">
                                                ดูแล {fcGroups[fcName].length} คน
                                            </span>
                                        </div>
                                    </td>
                                </tr>
                                {fcGroups[fcName].map((item, index) => (
                                    <tr key={index} className="text-center text-slate-800 leading-tight hover:bg-slate-50 transition-colors">
                                        <td className="border border-slate-300 px-3 py-3 align-middle font-mono font-bold text-slate-500">{item.id}</td>
                                        <td className="border border-slate-300 px-3 py-3 text-left align-middle font-bold truncate">{item.name} {item.surname}</td>
                                        <td className="border border-slate-300 px-3 py-3 align-middle font-medium">{item.branchCode}</td>
                                        <td className="border border-slate-300 px-3 py-3 text-left align-middle truncate">{item.branchName}</td>
                                        <td className={`border border-slate-300 px-3 py-3 align-middle ${getCellColor(item.studyStatus, 'study')}`}>{item.studyStatus}</td>
                                        <td className={`border border-slate-300 px-3 py-3 align-middle ${getCellColor(item.homeworkStatus, 'homework')}`}>{item.homeworkStatus}</td>
                                        <td className={`border border-slate-300 px-3 py-3 align-middle ${getCellColor(item.finalResult, 'final')}`}>{item.finalResult}</td>
                                    </tr>
                                ))}
                            </React.Fragment>
                          ))}
                        </tbody>
                      </table>
                  )}
                  <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                </div>
            </div>
          </div>
      );
  };

  // =========================================================
  // RENDER: HOME SCREEN
  // =========================================================
  if (currentScreen === 'home') {
      return (
          <div className="min-h-screen bg-slate-100 flex flex-col items-center justify-center p-6 font-sans relative overflow-hidden">
              {/* ตกแต่งพื้นหลัง */}
              <div className="absolute top-[-10%] left-[-10%] w-96 h-96 bg-blue-400 rounded-full mix-blend-multiply filter blur-[128px] opacity-40 animate-blob"></div>
              <div className="absolute top-[20%] right-[-10%] w-96 h-96 bg-indigo-400 rounded-full mix-blend-multiply filter blur-[128px] opacity-40 animate-blob animation-delay-2000"></div>
              <div className="absolute bottom-[-20%] left-[20%] w-96 h-96 bg-emerald-400 rounded-full mix-blend-multiply filter blur-[128px] opacity-40 animate-blob animation-delay-4000"></div>

              <div className="text-center mb-16 relative z-10">
                  <div className="bg-gradient-to-br from-indigo-600 to-blue-600 p-5 rounded-3xl shadow-2xl inline-block mb-6 transform hover:scale-105 transition-transform">
                      <FileSpreadsheet className="h-16 w-16 text-white" />
                  </div>
                  <h1 className="text-6xl font-black text-slate-800 tracking-tighter mb-4 drop-shadow-sm">ระบบจัดการฝึกอบรม <span className="text-transparent bg-clip-text bg-gradient-to-r from-indigo-600 to-blue-500">V2</span></h1>
                  <p className="text-slate-500 text-xl font-medium tracking-wide">Project Bottom Up (PI ฝ่าย) - กรุณาเลือกเมนูเพื่อเริ่มต้นทำงาน</p>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-8 max-w-6xl w-full relative z-10 px-4">
                  {/* ปุ่มเมนู 1 */}
                  <button onClick={() => setCurrentScreen('menu1')} className="bg-white/90 backdrop-blur-xl border-2 border-white hover:border-blue-400 transition-all duration-300 rounded-[2rem] p-10 shadow-xl hover:shadow-2xl hover:shadow-blue-500/20 hover:-translate-y-2 flex flex-col items-center text-center group cursor-pointer text-left relative overflow-hidden">
                      <div className="absolute top-0 right-0 w-32 h-32 bg-gradient-to-br from-blue-400 to-blue-600 rounded-full -mr-16 -mt-16 blur-2xl transition-transform duration-500 group-hover:scale-150 opacity-20"></div>
                      <div className="bg-gradient-to-br from-blue-100 to-blue-50 p-6 rounded-full mb-8 group-hover:scale-110 transition-transform duration-300 shadow-inner">
                          <ClipboardList className="h-12 w-12 text-blue-600" />
                      </div>
                      <h2 className="text-3xl font-black text-slate-800 mb-3">เมนู 1</h2>
                      <h3 className="text-xl font-bold text-blue-600 mb-4 bg-blue-50 px-4 py-1 rounded-full">ติดตามหลักสูตร</h3>
                      <p className="text-slate-500 text-base font-medium leading-relaxed">นำเข้าข้อมูลเพื่อสร้างแดชบอร์ดสรุปผล แยกรายงานตามเขต สาขา และ FC อัตโนมัติ</p>
                  </button>

                  {/* ปุ่มเมนู 2 */}
                  <button onClick={() => setCurrentScreen('menu2')} className="bg-white/90 backdrop-blur-xl border-2 border-white hover:border-indigo-400 transition-all duration-300 rounded-[2rem] p-10 shadow-xl hover:shadow-2xl hover:shadow-indigo-500/20 hover:-translate-y-2 flex flex-col items-center text-center group cursor-pointer text-left relative overflow-hidden">
                      <div className="absolute top-0 right-0 w-32 h-32 bg-gradient-to-br from-indigo-400 to-indigo-600 rounded-full -mr-16 -mt-16 blur-2xl transition-transform duration-500 group-hover:scale-150 opacity-20"></div>
                      <div className="bg-gradient-to-br from-indigo-100 to-indigo-50 p-6 rounded-full mb-8 group-hover:scale-110 transition-transform duration-300 shadow-inner">
                          <ClipboardCheck className="h-12 w-12 text-indigo-600" />
                      </div>
                      <h2 className="text-3xl font-black text-slate-800 mb-3">เมนู 2</h2>
                      <h3 className="text-xl font-bold text-indigo-600 mb-4 bg-indigo-50 px-4 py-1 rounded-full">คอนเฟิร์มรายชื่อ</h3>
                      <p className="text-slate-500 text-base font-medium leading-relaxed">จัดกลุ่มรายชื่อตามฝ่าย (OPT3) สร้างภาพตารางสวยงามพร้อมข้อความสำหรับส่งไลน์ทันที</p>
                  </button>

                  {/* ปุ่มเมนู 3 */}
                  <button onClick={() => setCurrentScreen('menu3')} className="bg-white/90 backdrop-blur-xl border-2 border-white hover:border-emerald-400 transition-all duration-300 rounded-[2rem] p-10 shadow-xl hover:shadow-2xl hover:shadow-emerald-500/20 hover:-translate-y-2 flex flex-col items-center text-center group cursor-pointer text-left relative overflow-hidden">
                      <div className="absolute top-0 right-0 w-32 h-32 bg-gradient-to-br from-emerald-400 to-emerald-600 rounded-full -mr-16 -mt-16 blur-2xl transition-transform duration-500 group-hover:scale-150 opacity-20"></div>
                      <div className="bg-gradient-to-br from-emerald-100 to-emerald-50 p-6 rounded-full mb-8 group-hover:scale-110 transition-transform duration-300 shadow-inner">
                          <BookOpen className="h-12 w-12 text-emerald-600" />
                      </div>
                      <h2 className="text-3xl font-black text-slate-800 mb-3">เมนู 3</h2>
                      <h3 className="text-xl font-bold text-emerald-600 mb-4 bg-emerald-50 px-4 py-1 rounded-full">สรุป All Learning</h3>
                      <p className="text-slate-500 text-base font-medium leading-relaxed">แปลงไฟล์จากระบบให้เป็นตารางสรุปผลสวยงาม (ลากคลุมสาดสีได้เหมือน Excel)</p>
                  </button>
              </div>
          </div>
      );
  }

  // =========================================================
  // RENDER: APP SCREEN (เมื่อเลือกเมนูแล้ว)
  // =========================================================
  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900 pb-20">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20 shadow-sm backdrop-blur-md bg-white/90">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex items-center justify-between py-4">
            
            <div className="flex items-center space-x-6">
                <button onClick={() => setCurrentScreen('home')} className="flex items-center space-x-2 text-slate-600 hover:text-white bg-slate-100 hover:bg-slate-800 px-5 py-2.5 rounded-xl font-bold transition-all shadow-sm hover:shadow-md">
                    <ArrowLeft className="h-5 w-5" /> <span>กลับหน้าเมนูหลัก</span>
                </button>
                <div className="h-8 w-px bg-slate-300"></div>
                <h1 className="text-2xl font-black text-slate-800 tracking-tight flex items-center">
                    {currentScreen === 'menu1' && <><div className="bg-blue-100 p-2 rounded-lg mr-3"><ClipboardList className="h-6 w-6 text-blue-600" /></div>เมนู 1: <span className="text-blue-600 ml-2">ติดตามหลักสูตร</span></>}
                    {currentScreen === 'menu2' && <><div className="bg-indigo-100 p-2 rounded-lg mr-3"><ClipboardCheck className="h-6 w-6 text-indigo-600" /></div>เมนู 2: <span className="text-indigo-600 ml-2">คอนเฟิร์มรายชื่อ</span></>}
                    {currentScreen === 'menu3' && <><div className="bg-emerald-100 p-2 rounded-lg mr-3"><BookOpen className="h-6 w-6 text-emerald-600" /></div>เมนู 3: <span className="text-emerald-600 ml-2">สรุป All Learning</span></>}
                </h1>
            </div>

          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10">
        
        {/* ======================= MENU 1 ======================= */}
        {currentScreen === 'menu1' && (
          <div className="animate-fade-in">
            <div className="flex space-x-3 mb-8 justify-end">
               <button onClick={() => setViewMode('input')} className={`px-6 py-3 rounded-xl text-sm font-bold transition-all flex items-center space-x-2 shadow-sm border-2 ${viewMode === 'input' ? 'bg-blue-50 text-blue-700 border-blue-500 shadow-md' : 'bg-white text-slate-600 hover:bg-slate-50 border-transparent hover:border-slate-300'}`}>
                <Upload className="h-5 w-5" /> <span>หน้านำเข้าข้อมูล</span>
              </button>
              <button onClick={() => setViewMode('dashboard')} className={`px-6 py-3 rounded-xl text-sm font-bold transition-all flex items-center space-x-2 shadow-sm border-2 ${viewMode === 'dashboard' ? 'bg-blue-50 text-blue-700 border-blue-500 shadow-md' : 'bg-white text-slate-600 hover:bg-slate-50 border-transparent hover:border-slate-300'}`} disabled={parsedData.length === 0}>
                <LayoutDashboard className="h-5 w-5" /> <span>ดูแดชบอร์ดสรุปผล</span>
              </button>
            </div>

            {viewMode === 'input' && (
              <div className="max-w-6xl mx-auto">
                <div className="bg-white rounded-3xl shadow-xl border border-slate-200 p-8 overflow-hidden relative">
                  <div className="absolute top-0 left-0 w-full h-2 bg-gradient-to-r from-blue-400 to-blue-600"></div>
                  
                  <div className="flex justify-between items-center mb-6">
                      <div>
                          <h2 className="text-2xl font-black flex items-center text-slate-800 mb-2"><Upload className="h-7 w-7 mr-3 text-blue-600" /> วางข้อมูลจากตาราง Excel</h2>
                          <p className="text-slate-500 font-medium ml-10 text-sm">คลิกที่ช่อง A1 แล้วกด <kbd className="bg-slate-100 border border-slate-300 px-2 py-1 rounded-md text-xs mx-1">Ctrl</kbd> + <kbd className="bg-slate-100 border border-slate-300 px-2 py-1 rounded-md text-xs mx-1">V</kbd> เพื่อวางข้อมูลทั้งหมดได้เลย (ต้องมีคอลัมน์ "รหัสพนักงาน" และ "ชื่อ")</p>
                      </div>
                      <button onClick={loadDemoDataMenu1} className="px-5 py-2.5 bg-blue-50 hover:bg-blue-100 text-blue-700 rounded-xl font-bold transition-colors shadow-sm border border-blue-200 flex items-center">
                          <Layers className="h-4 w-4 mr-2"/> โหลดข้อมูลตัวอย่าง
                      </button>
                  </div>
                  
                  <div className="border-2 border-slate-300 rounded-xl overflow-hidden bg-slate-50 relative z-0 shadow-inner">
                      <HotTable
                        ref={menu1InputRef}
                        data={emptyGrid20x10}
                        colHeaders={true}
                        rowHeaders={true}
                        width="100%"
                        height="400"
                        licenseKey="non-commercial-and-evaluation"
                        contextMenu={true}
                        autoRowSize={true}
                        autoColumnSize={true}
                        className="custom-handsontable"
                      />
                  </div>

                  <div className="mt-8 flex justify-end border-t border-slate-100 pt-6">
                    <button onClick={processData} className="bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 text-white px-10 py-4 rounded-xl font-black transition-all flex items-center shadow-lg hover:shadow-xl hover:-translate-y-1 text-lg">
                      <Save className="h-6 w-6 mr-3" /> ประมวลผลข้อมูลและสร้างรายงาน
                    </button>
                  </div>
                </div>
              </div>
            )}

            {viewMode === 'dashboard' && parsedData.length > 0 && (
              <div className="space-y-8 animate-fade-in">
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                  <StatCard title="ผู้เข้าอบรมทั้งหมด" value={stats.total} icon={<UserX className="h-8 w-8 text-blue-600" />} color="bg-blue-100" />
                  <StatCard title="เรียนจบ/สอบผ่านแล้ว" value={stats.finalPassed} icon={<CheckSquare className="h-8 w-8 text-emerald-600" />} color="bg-emerald-100" />
                  <StatCard title="กำลังเรียน" value={stats.studying} icon={<ClipboardList className="h-8 w-8 text-yellow-600" />} color="bg-yellow-100" />
                  <StatCard title="ยังไม่เริ่มเรียน" value={stats.notStarted} icon={<AlertCircle className="h-8 w-8 text-red-600" />} color="bg-red-100" />
                </div>

                <div className="bg-white rounded-2xl shadow-lg border border-slate-200 overflow-hidden">
                  <div className="flex border-b-2 border-slate-200 bg-slate-50 overflow-x-auto px-4 pt-4">
                    <TabButton active={activeTab === 'overview'} onClick={() => setActiveTab('overview')} icon={<Layers className="w-5 h-5"/>} label="ติดตาม (ยังไม่ผ่าน)" />
                    <TabButton active={activeTab === 'completed'} onClick={() => setActiveTab('completed')} icon={<UserCheck className="w-5 h-5"/>} label="ทำเนียบคนเก่ง" />
                    <TabButton active={activeTab === 'fc'} onClick={() => setActiveTab('fc')} icon={<LayoutDashboard className="w-5 h-5"/>} label="สรุปราย FC" />
                    <TabButton active={activeTab === 'district'} onClick={() => setActiveTab('district')} icon={<CheckSquare className="w-5 h-5"/>} label="สรุปรายเขต" />
                    <TabButton active={activeTab === 'branch'} onClick={() => setActiveTab('branch')} icon={<Store className="w-5 h-5"/>} label="แจ้งรายสาขา (ร้าน)" />
                    <TabButton active={activeTab === 'tracking'} onClick={() => setActiveTab('tracking')} icon={<AlertCircle className="w-5 h-5"/>} label="กลุ่มต้องตามด่วน!" isDanger />
                  </div>
                  
                  <div className="p-8 bg-slate-50/50">
                    {activeTab === 'overview' && (
                      <div className="space-y-8 animate-fade-in">
                          <div className="flex items-center justify-between mb-8">
                            <div>
                                <h3 className="text-2xl font-black text-slate-800">รายงานติดตาม (แยกตามเขต)</h3>
                                <p className="text-slate-500 font-medium">เฉพาะผู้ที่ยังไม่ผ่านการอบรม หรือยังค้างส่งการบ้าน</p>
                            </div>
                            <button onClick={() => handleDownloadBatch(districts, 'report', 'รายงานติดตาม')} className="flex items-center space-x-2 bg-slate-800 hover:bg-black text-white px-6 py-3 rounded-xl text-sm font-bold shadow-lg transition-transform hover:-translate-y-0.5">
                              <Layers className="h-5 w-5" /> <span>ดาวน์โหลดรูปทุกเขตพร้อมกัน</span>
                          </button>
                          </div>
                          <div className="grid grid-cols-1 gap-12">
                           {districts.map((district, idx) => {
                             const districtData = parsedData.filter(d => d.district === district);
                             const department = districtData[0]?.department || 'ไม่ระบุ';
                             const pendingData = districtData.filter(item => !isStudentPassed(item));
                             
                             if (pendingData.length === 0) return null;

                             return (
                               <DistrictReportTable 
                                  key={idx} 
                                  district={district} 
                                  department={department} 
                                  data={pendingData} 
                                  isCompletedReport={false} 
                               />
                             );
                           })}
                           {districts.every(d => parsedData.filter(p => p.district === d && !isStudentPassed(p)).length === 0) && (
                               <div className="text-center py-20 bg-white rounded-2xl shadow border-2 border-dashed border-slate-300">
                                   <div className="text-6xl mb-4">🎉</div>
                                   <h3 className="text-2xl font-black text-emerald-600 mb-2">ยอดเยี่ยมมาก! ไม่มีรายชื่อตกค้าง</h3>
                                   <p className="text-slate-500 font-medium">พนักงานทุกคนผ่านการอบรมและส่งการบ้านครบถ้วนแล้ว</p>
                               </div>
                           )}
                          </div>
                      </div>
                    )}

                    {activeTab === 'completed' && (
                      <div className="space-y-12 animate-fade-in">
                         <div className="mb-12">
                             <div className="flex justify-between items-center bg-gradient-to-r from-emerald-50 to-green-50 p-6 rounded-2xl border border-emerald-200 mb-8 shadow-sm">
                                <div className="flex items-center space-x-4">
                                    <div className="bg-white p-3 rounded-xl shadow-sm"><UserCheck className="h-8 w-8 text-emerald-600" /></div>
                                    <div>
                                        <h3 className="text-xl font-black text-emerald-900">ทำเนียบผู้ผ่านการอบรม (รวมทั้งหมด)</h3>
                                        <p className="text-emerald-700 font-medium text-sm">รายชื่อพนักงานที่ทำผลงานครบถ้วนแล้ว (ไม่แยกเขต)</p>
                                    </div>
                                </div>
                                <button onClick={() => handleDownloadImage('report-completed-all', 'รายงานผู้ผ่าน_รวมทั้งหมด')} className="flex items-center space-x-2 bg-emerald-600 hover:bg-emerald-700 text-white px-8 py-4 rounded-xl text-base font-black shadow-lg hover:-translate-y-1 transition-all">
                                    <Download className="h-6 w-6" /> <span>บันทึกตารางรวม</span>
                                </button>
                             </div>

                             <div className="bg-white rounded-2xl p-6 shadow-xl border border-slate-200">
                                <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-4">
                                    <div className="p-10 bg-white border border-slate-200 shadow-sm rounded-xl mx-auto" id="report-completed-all" style={{ minWidth: '1600px', width: '1600px' }}>
                                        <TrackingHeader 
                                            title="ทำเนียบคนเก่ง: ผู้ผ่านการอบรม" 
                                            subtitle={`รายชื่อพนักงานที่ผ่านการอบรมและส่งงานครบถ้วนทั้งหมด (${parsedData.filter(item => isStudentPassed(item)).length} คน)`} 
                                            color="green" 
                                            icon={UserCheck} 
                                        />
                                        <TrackingTable 
                                            data={parsedData.filter(item => isStudentPassed(item))} 
                                            theme="green" 
                                            getCellColor={getCellColor} 
                                        />
                                        <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                                    </div>
                                </div>
                             </div>
                         </div>
                         
                         <div className="flex items-center justify-center my-12">
                             <div className="h-px bg-slate-300 w-full max-w-xs"></div>
                             <span className="px-4 text-slate-400 font-black tracking-widest">หรือแยกตามเขต</span>
                             <div className="h-px bg-slate-300 w-full max-w-xs"></div>
                         </div>

                          <div className="flex items-center justify-between mb-8">
                            <h3 className="text-2xl font-black text-emerald-800">รายงานรายชื่อผู้ที่ผ่านแล้ว (แยกตามเขต)</h3>
                            <button onClick={() => handleDownloadBatch(districts, 'report-completed', 'รายงานผู้ผ่าน')} className="flex items-center space-x-2 bg-slate-800 hover:bg-black text-white px-6 py-3 rounded-xl text-sm font-bold shadow-lg transition-transform hover:-translate-y-0.5">
                              <UserCheck className="h-5 w-5" /> <span>ดาวน์โหลดแยกทุกเขตพร้อมกัน</span>
                          </button>
                          </div>
                          <div className="grid grid-cols-1 gap-12">
                           {districts.map((district, idx) => {
                             const districtData = parsedData.filter(d => d.district === district);
                             const department = districtData[0]?.department || 'ไม่ระบุ';
                             const completedData = districtData.filter(item => isStudentPassed(item));
                             
                             if (completedData.length === 0) return null; 

                             return (
                               <DistrictReportTable 
                                  key={idx} 
                                  district={district} 
                                  department={department} 
                                  data={completedData} 
                                  isCompletedReport={true} 
                               />
                             );
                           })}
                            {districts.every(d => parsedData.filter(p => p.district === d && isStudentPassed(p)).length === 0) && (
                               <div className="text-center py-20 bg-white rounded-2xl shadow border-2 border-dashed border-slate-300">
                                   <div className="text-6xl mb-4">🥲</div>
                                   <h3 className="text-2xl font-black text-slate-500 mb-2">ยังไม่มีผู้ที่ผ่านการอบรม</h3>
                               </div>
                           )}
                          </div>
                      </div>
                    )}

                    {activeTab === 'fc' && (
                        <div className="space-y-12 animate-fade-in">
                          <div className="flex justify-end mb-6">
                             <button onClick={() => handleDownloadBatch(departments, 'summary-fc', 'สรุปFC')} className="flex items-center space-x-2 bg-slate-800 hover:bg-black text-white px-6 py-3 rounded-xl text-sm font-bold shadow-lg hover:-translate-y-0.5 transition-all">
                                <Layers className="h-5 w-5" /> <span>ดาวน์โหลดตารางสรุป FC ทั้งหมด</span>
                             </button>
                          </div>
                          {departments.map((deptName, idx) => {
                             const deptData = departmentSummary[deptName];
                             if (!deptData) return null;

                             return (
                                <div key={idx} className="bg-white rounded-2xl p-6 shadow-lg border border-slate-200">
                                    <div className="flex justify-between items-center mb-6">
                                        <h3 className="text-2xl font-black text-slate-800 border-l-4 border-blue-500 pl-4">ตารางสรุปผลราย FC <span className="text-slate-500 text-lg">(ฝ่าย: {deptName})</span></h3>
                                        <button onClick={() => handleDownloadImage(`summary-fc-${idx}`, `สรุปFC_${deptName}`)} className="flex items-center space-x-2 bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-xl text-sm font-bold shadow-md transition-all hover:-translate-y-0.5">
                                            <Download className="h-5 w-5" /> <span>บันทึกตารางฝ่ายนี้</span>
                                        </button>
                                    </div>
                                    <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-4">
                                        <div className="p-10 bg-white border border-slate-200 shadow-sm rounded-xl mx-auto" id={`summary-fc-${idx}`} style={{ minWidth: '1800px', width: '1800px' }}>
                                            <div className="mb-8 border-b-4 border-blue-500 pb-6 bg-gradient-to-r from-blue-50 to-white p-6 rounded-t-xl flex justify-between items-end">
                                                <div>
                                                    <h2 className="text-4xl font-black text-blue-900 mb-3">ตารางสรุปผลงานแยกราย FC (แบบละเอียด)</h2>
                                                    <div className="inline-block bg-blue-600 text-white px-6 py-2 rounded-lg text-xl font-bold shadow-sm">สังกัด: {deptName}</div>
                                                </div>
                                                <div className="text-right bg-white px-6 py-3 rounded-xl border border-slate-200 shadow-sm">
                                                    <p className="text-slate-500 font-medium mb-1">อัปเดตข้อมูล ณ วันที่</p>
                                                    <p className="text-2xl font-black text-slate-800">{new Date().toLocaleDateString('th-TH')}</p>
                                                </div>
                                            </div>
                                            <table className="w-full text-sm border-collapse border-2 border-slate-300 font-sans table-fixed bg-white">
                                                <thead>
                                                    <tr className="bg-slate-800 text-white text-center text-sm shadow-sm">
                                                        <th className="border border-slate-400 px-3 py-4 w-48 bg-slate-900 font-bold" rowSpan="2">ชื่อ FC</th>
                                                        <th className="border border-slate-400 px-3 py-4 w-48 bg-slate-900 font-bold" rowSpan="2">เขตที่ดูแล</th>
                                                        <th className="border border-slate-400 px-3 py-4 w-16 bg-slate-900 font-bold" rowSpan="2">รวม</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-blue-600 font-bold tracking-widest" colSpan="3">สถานะการเรียน</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-purple-600 font-bold tracking-widest" colSpan="4">การส่งการบ้าน</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-emerald-600 font-bold tracking-widest" colSpan="2">สรุปผลภาพรวม</th>
                                                    </tr>
                                                    <tr className="bg-slate-50 text-slate-800 text-center text-xs">
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-blue-100 text-blue-800 font-black">ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-blue-50 text-blue-700 font-bold">กำลังเรียน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-slate-100 text-slate-500 font-bold">ยังไม่เริ่ม</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-purple-100 text-purple-800 font-black">ตรวจผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-purple-50 text-purple-700 font-bold">รอตรวจ</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-red-50 text-red-600 font-bold">ไม่ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-slate-100 text-slate-500 font-bold">ยังไม่ส่ง</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-emerald-100 text-emerald-800 font-black text-sm">ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-16 bg-rose-100 text-rose-700 font-black text-sm">ไม่ผ่าน</th>
                                                    </tr>
                                                </thead>
                                                <tbody className="divide-y divide-slate-200">
                                                    {deptData.fcDetailedList.map((fc, fcIdx) => {
                                                        const prevFC = fcIdx > 0 ? deptData.fcDetailedList[fcIdx - 1] : null;
                                                        const isNewGroup = prevFC && fc.primaryDistrict !== prevFC.primaryDistrict;
                                                        return (
                                                            <React.Fragment key={fcIdx}>
                                                                {isNewGroup && (
                                                                    <tr><td colSpan="12" className="border-0 h-4 bg-slate-100 border-y-2 border-slate-300"></td></tr>
                                                                )}
                                                                {fc.districts.map((dist, distIdx) => (
                                                                    <tr key={`${fcIdx}-${distIdx}`} className="text-slate-800 bg-white hover:bg-slate-50 transition-colors">
                                                                        {distIdx === 0 && (
                                                                            <td className="border border-slate-300 px-4 py-3 font-black text-left align-middle bg-slate-50 text-base" rowSpan={fc.districts.length}>
                                                                                {fc.name}
                                                                            </td>
                                                                        )}
                                                                        <td className="border border-slate-300 px-4 py-3 text-left align-middle font-bold text-slate-700">
                                                                            {dist.name}
                                                                        </td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center font-black align-middle text-lg bg-slate-50">{dist.total}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-blue-700 font-bold align-middle">{dist.studyPassed}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center align-middle font-medium text-slate-600">{dist.studyStudying}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-slate-400 align-middle">{dist.studyNotStarted}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-purple-700 font-bold align-middle">{dist.hwPassed}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-purple-600 font-medium align-middle">{dist.hwWaiting}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-red-500 font-bold align-middle">{dist.hwFailed}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center text-slate-400 align-middle">{dist.hwPending}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center font-black text-emerald-700 align-middle bg-emerald-50 text-xl">{dist.finalPassed}</td>
                                                                        <td className="border border-slate-300 px-2 py-3 text-center font-black text-rose-600 align-middle bg-rose-50 text-xl">{dist.finalFailed}</td>
                                                                    </tr>
                                                                ))}
                                                            </React.Fragment>
                                                        );
                                                    })}
                                                </tbody>
                                            </table>
                                            <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                                        </div>
                                    </div>
                                </div>
                             );
                          })}
                        </div>
                    )}

                    {activeTab === 'district' && (
                        <div className="space-y-12 animate-fade-in">
                          <div className="flex justify-end mb-6">
                             <button onClick={() => handleDownloadBatch(departments, 'summary-dist', 'สรุปเขต')} className="flex items-center space-x-2 bg-slate-800 hover:bg-black text-white px-6 py-3 rounded-xl text-sm font-bold shadow-lg hover:-translate-y-0.5 transition-all">
                                <Layers className="h-5 w-5" /> <span>ดาวน์โหลดตารางสรุปเขตทั้งหมด</span>
                             </button>
                          </div>
                          {departments.map((deptName, idx) => {
                             const deptData = departmentSummary[deptName];
                             if (!deptData) return null;

                             return (
                                <div key={idx} className="bg-white rounded-2xl p-6 shadow-lg border border-slate-200">
                                    <div className="flex justify-between items-center mb-6">
                                        <h3 className="text-2xl font-black text-slate-800 border-l-4 border-indigo-500 pl-4">ตารางสรุปผลรายเขต <span className="text-slate-500 text-lg">(ฝ่าย: {deptName})</span></h3>
                                        <button onClick={() => handleDownloadImage(`summary-dist-${idx}`, `สรุปเขต_${deptName}`)} className="flex items-center space-x-2 bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-xl text-sm font-bold shadow-md transition-all hover:-translate-y-0.5">
                                            <Download className="h-5 w-5" /> <span>บันทึกตารางฝ่ายนี้</span>
                                        </button>
                                    </div>
                                    <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-4">
                                        <div className="p-10 bg-white border border-slate-200 shadow-sm rounded-xl mx-auto" id={`summary-dist-${idx}`} style={{ minWidth: '1800px', width: '1800px' }}>
                                            <div className="mb-8 border-b-4 border-indigo-500 pb-6 bg-gradient-to-r from-indigo-50 to-white p-6 rounded-t-xl flex justify-between items-end">
                                                <div>
                                                    <h2 className="text-4xl font-black text-indigo-900 mb-3">ตารางสรุปผลงานแยกรายเขต (แบบละเอียด)</h2>
                                                    <div className="inline-block bg-indigo-600 text-white px-6 py-2 rounded-lg text-xl font-bold shadow-sm">สังกัด: {deptName}</div>
                                                </div>
                                                <div className="text-right bg-white px-6 py-3 rounded-xl border border-slate-200 shadow-sm">
                                                    <p className="text-slate-500 font-medium mb-1">อัปเดตข้อมูล ณ วันที่</p>
                                                    <p className="text-2xl font-black text-slate-800">{new Date().toLocaleDateString('th-TH')}</p>
                                                </div>
                                            </div>
                                            <table className="w-full text-sm border-collapse border-2 border-slate-300 font-sans table-fixed bg-white">
                                                <thead>
                                                    <tr className="bg-slate-800 text-white text-center text-sm shadow-sm">
                                                        <th className="border border-slate-400 px-3 py-4 bg-slate-900 font-bold" colSpan="2">ข้อมูลทั่วไป</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-blue-600 font-bold tracking-widest" colSpan="3">สถานะการเรียน</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-purple-600 font-bold tracking-widest" colSpan="4">การส่งการบ้าน</th>
                                                        <th className="border border-slate-400 px-3 py-4 bg-emerald-600 font-bold tracking-widest" colSpan="2">สรุปผลภาพรวม</th>
                                                    </tr>
                                                    <tr className="bg-slate-50 text-slate-800 text-center text-xs">
                                                        <th className="border border-slate-300 px-3 py-3 w-64 text-left font-black">ชื่อเขต</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-24 font-black">รวม (คน)</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-blue-100 text-blue-800 font-black">ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-blue-50 text-blue-700 font-bold">กำลังเรียน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-slate-100 text-slate-500 font-bold">ยังไม่เริ่ม</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-purple-100 text-purple-800 font-black">ตรวจผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-purple-50 text-purple-700 font-bold">รอตรวจ</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-red-50 text-red-600 font-bold">ไม่ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-slate-100 text-slate-500 font-bold">ยังไม่ส่ง</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-emerald-100 text-emerald-800 font-black text-sm">ผ่าน</th>
                                                        <th className="border border-slate-300 px-2 py-3 w-20 bg-rose-100 text-rose-700 font-black text-sm">ไม่ผ่าน</th>
                                                    </tr>
                                                </thead>
                                                <tbody className="divide-y divide-slate-200">
                                                    {deptData.districtList.map((dist, dIdx) => (
                                                        <tr key={dIdx} className="text-slate-800 bg-white hover:bg-slate-50 transition-colors">
                                                            <td className="border border-slate-300 px-4 py-3 font-black text-left align-middle">{dist.name}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center font-black align-middle bg-slate-100 text-lg">{dist.total}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-blue-700 font-bold align-middle">{dist.studyPassed}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center align-middle font-medium text-slate-600">{dist.studyStudying}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-slate-400 align-middle">{dist.studyNotStarted}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-purple-700 font-bold align-middle">{dist.hwPassed}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-purple-600 font-medium align-middle">{dist.hwWaiting}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-red-500 font-bold align-middle">{dist.hwFailed}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center text-slate-400 align-middle">{dist.hwPending}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center font-black text-emerald-700 align-middle bg-emerald-50 text-xl">{dist.finalPassed}</td>
                                                            <td className="border border-slate-300 px-2 py-3 text-center font-black text-rose-600 align-middle bg-rose-50 text-xl">{dist.finalFailed}</td>
                                                        </tr>
                                                    ))}
                                                    <tr className="bg-slate-800 text-white font-black text-lg shadow-inner">
                                                        <td className="border border-slate-600 px-4 py-4 text-right tracking-wider">รวมทั้งสิ้น (ฝ่าย {deptName})</td>
                                                        <td className="border border-slate-600 px-3 py-4 text-center text-xl bg-slate-900">{deptData.grandTotal.total}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-blue-300">{deptData.grandTotal.studyPassed}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-slate-300 font-medium">{deptData.grandTotal.studyStudying}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-slate-500 font-medium">{deptData.grandTotal.studyNotStarted}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-purple-300">{deptData.grandTotal.hwPassed}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-purple-200 font-medium">{deptData.grandTotal.hwWaiting}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-rose-400">{deptData.grandTotal.hwFailed}</td>
                                                        <td className="border border-slate-600 px-2 py-4 text-center text-slate-500 font-medium">{deptData.grandTotal.hwPending}</td>
                                                        <td className="border border-slate-600 px-3 py-4 text-center text-emerald-400 bg-slate-900 text-2xl">{deptData.grandTotal.finalPassed}</td>
                                                        <td className="border border-slate-600 px-3 py-4 text-center text-rose-500 bg-slate-900 text-2xl">{deptData.grandTotal.finalFailed}</td>
                                                    </tr>
                                                </tbody>
                                            </table>
                                            <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                                        </div>
                                    </div>
                                </div>
                             );
                          })}
                        </div>
                    )}

                    {activeTab === 'branch' && (
                        <div className="space-y-12 animate-fade-in">
                            <div className="flex justify-between items-center bg-gradient-to-r from-indigo-50 to-purple-50 p-6 rounded-2xl border border-indigo-200 mb-8 shadow-sm">
                                <div className="flex items-center space-x-4">
                                    <div className="bg-white p-3 rounded-xl shadow-sm"><Store className="h-8 w-8 text-indigo-600" /></div>
                                    <div>
                                        <h3 className="text-xl font-black text-indigo-900">สรุปรายสาขา (สำหรับส่งให้ร้าน)</h3>
                                        <p className="text-sm font-medium text-indigo-700">แสดงเฉพาะสาขาที่มีรายชื่อต้องติดตามด่วน (ค้างส่ง / ตรวจไม่ผ่าน)</p>
                                    </div>
                                </div>
                                <button 
                                    onClick={() => handleDownloadBatch(departments, 'summary-branch', 'สรุปสาขา')}
                                    className="flex items-center space-x-2 bg-indigo-600 hover:bg-indigo-700 text-white px-8 py-4 rounded-xl text-base font-black shadow-lg transition-all hover:-translate-y-1"
                                >
                                    <Layers className="h-6 w-6" />
                                    <span>ดาวน์โหลดทุกฝ่ายพร้อมกัน</span>
                                </button>
                            </div>

                            {departments.map((deptName, idx) => {
                                const districtList = branchSummary[deptName];
                                if (!districtList || districtList.length === 0) return null;

                                return (
                                    <div key={idx} className="bg-white rounded-2xl p-6 shadow-lg border border-slate-200">
                                        <div className="flex justify-between items-center mb-6">
                                            <h3 className="text-2xl font-black text-slate-800 border-l-4 border-indigo-500 pl-4">แจ้งรายสาขา <span className="text-slate-500 text-lg">(ฝ่าย: {deptName})</span></h3>
                                            <button 
                                                onClick={() => handleDownloadImage(`summary-branch-${idx}`, `สรุปสาขา_${deptName}`)}
                                                className="flex items-center space-x-2 bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-3 rounded-xl text-sm font-bold shadow-md transition-all hover:-translate-y-0.5"
                                            >
                                                <Download className="h-5 w-5" />
                                                <span>บันทึกรูปภาพฝ่ายนี้</span>
                                            </button>
                                        </div>
                                        
                                        <div className="overflow-x-auto bg-slate-50 border border-slate-200 rounded-xl p-4">
                                            <div className="p-10 bg-white border border-slate-200 shadow-sm rounded-xl mx-auto" id={`summary-branch-${idx}`} style={{ minWidth: '1600px', width: '1600px' }}>
                                                <div className="mb-10 border-b-4 border-indigo-500 pb-6 bg-gradient-to-r from-indigo-50 to-white p-8 rounded-t-2xl flex justify-between items-end">
                                                    <div>
                                                        <h2 className="text-5xl font-black text-indigo-900 mb-4 tracking-tight">แจ้งติดตามการอบรม (รายสาขา)</h2>
                                                        <div className="inline-block bg-indigo-600 text-white px-6 py-2 rounded-xl text-2xl font-bold shadow-sm">
                                                            สังกัดฝ่าย: {deptName}
                                                        </div>
                                                    </div>
                                                    <div className="text-right bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                                                        <p className="text-slate-500 font-bold mb-1">ข้อมูล ณ วันที่</p>
                                                        <p className="text-3xl font-black text-slate-800">{new Date().toLocaleDateString('th-TH')}</p>
                                                    </div>
                                                </div>

                                                <div className="space-y-12">
                                                    {districtList.map((district, dIdx) => (
                                                        <div key={dIdx} className="mb-8 break-inside-avoid bg-slate-50 p-6 rounded-2xl border border-slate-200">
                                                            <div className="flex items-center mb-6">
                                                                <div className="bg-indigo-800 text-white text-2xl font-black px-6 py-2 rounded-l-xl shadow-md z-10 tracking-wide">
                                                                    เขต: {district.name}
                                                                </div>
                                                                <div className="bg-rose-100 text-rose-800 text-lg font-black px-6 py-2 rounded-r-xl border border-rose-200 shadow-md -ml-2 z-0">
                                                                    ต้องติดตามด่วน {district.totalIssues} รายการ
                                                                </div>
                                                                <div className="flex-grow border-b-4 border-dashed border-indigo-200 ml-4 opacity-50"></div>
                                                            </div>

                                                            <div className="grid grid-cols-4 gap-6">
                                                                {district.branches.map((branch, bIdx) => (
                                                                    <div key={bIdx} className="border-2 border-slate-200 rounded-2xl overflow-hidden flex flex-col bg-white shadow-sm hover:shadow-lg transition-all transform hover:-translate-y-1">
                                                                        <div className="bg-white p-4 border-b-2 border-slate-100 flex flex-col items-center justify-center text-center h-28">
                                                                            <div className="text-4xl font-black text-indigo-700 leading-none mb-2">{branch.code}</div>
                                                                            <div className="text-base font-bold text-slate-600 leading-tight px-2">{branch.name}</div>
                                                                        </div>
                                                                        
                                                                        <div className="flex-grow bg-gradient-to-b from-slate-50 to-slate-100 flex flex-col items-center justify-center p-6">
                                                                            <div className="text-sm font-black text-slate-400 uppercase tracking-widest mb-2">จำนวนพนักงาน</div>
                                                                            <div className="text-6xl font-black text-rose-600 drop-shadow-md">{branch.count}</div>
                                                                            <div className="text-sm font-bold text-rose-400 mt-2 bg-rose-50 px-3 py-1 rounded-full">คน</div>
                                                                        </div>
                                                                    </div>
                                                                ))}
                                                            </div>
                                                        </div>
                                                    ))}
                                                </div>
                                                
                                                <div className="mt-10 text-right font-bold text-slate-300 text-sm uppercase tracking-widest">Generated by Training Tracker System</div>
                                            </div>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    )}

                    {activeTab === 'tracking' && (
                        <div className="space-y-12 animate-fade-in">
                          <div className="flex justify-between items-center bg-gradient-to-r from-blue-50 to-rose-50 p-6 rounded-2xl border border-blue-200 mb-8 shadow-sm">
                            <div className="flex items-center space-x-4">
                                <div className="bg-white p-3 rounded-xl shadow-sm"><AlertCircle className="h-8 w-8 text-blue-600" /></div>
                                <div>
                                    <h3 className="text-xl font-black text-slate-800">กลุ่มต้องติดตามด่วน (รวมทุกเขต/ฝ่าย)</h3>
                                    <p className="text-slate-600 font-medium text-sm">รายชื่อพนักงานที่ต้องเร่งดำเนินการแก้ไขการบ้านหรือเร่งส่งงาน</p>
                                </div>
                            </div>
                            <button onClick={handleDownloadAllTracking} className="flex items-center space-x-2 bg-slate-800 hover:bg-black text-white px-8 py-4 rounded-xl text-base font-black shadow-lg hover:-translate-y-1 transition-all">
                                <Layers className="h-6 w-6" /> <span>ดาวน์โหลดรูปภาพทั้งหมด</span>
                            </button>
                          </div>
                          
                          <TrackingCard title="กลุ่มที่ 1: ต้องแก้ไข (ตรวจไม่ผ่าน)" count={globalTracking.failed.length} color="red" icon={AlertCircle} onDownload={() => handleDownloadImage('tracking-report-failed', 'ติดตาม_ต้องแก้ไข_ไม่ผ่าน')}>
                             <div className="p-8 bg-white" id="tracking-report-failed" style={{ minWidth: '1600px', width: '1600px' }}>
                                 <TrackingHeader title="⚠️ กลุ่มเร่งด่วน: ตรวจไม่ผ่าน" subtitle="รายชื่อพนักงานที่ส่งการบ้านแล้ว แต่ตรวจไม่ผ่าน (ต้องส่งวิดีโอใหม่)" color="red" icon={AlertCircle} />
                                 <TrackingTable data={globalTracking.failed} theme="red" getCellColor={getCellColor} />
                                 <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                             </div>
                          </TrackingCard>

                          <TrackingCard title="กลุ่มที่ 2: รอตรวจสอบ (ส่งแล้ว)" count={globalTracking.waiting.length} color="yellow" icon={Clock} onDownload={() => handleDownloadImage('tracking-report-waiting', 'ติดตาม_รอตรวจสอบ')}>
                             <div className="p-8 bg-white" id="tracking-report-waiting" style={{ minWidth: '1600px', width: '1600px' }}>
                                 <TrackingHeader title="⏳ กลุ่มรอตรวจสอบผล" subtitle="รายชื่อพนักงานที่ส่งการบ้านเข้ามาแล้ว (กำลังรอหัวหน้าตรวจผล)" color="yellow" icon={Clock} />
                                 <TrackingTable data={globalTracking.waiting} theme="yellow" getCellColor={getCellColor} />
                                 <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                             </div>
                          </TrackingCard>

                          <TrackingCard title="กลุ่มที่ 3: เรียนจบแล้ว แต่ยังไม่ส่งงาน" count={globalTracking.missing.length} color="red-dark" icon={FileWarning} onDownload={() => handleDownloadImage('tracking-report-missing', 'ติดตาม_เรียนจบ_ค้างส่ง')}>
                             <div className="p-8 bg-white" id="tracking-report-missing" style={{ minWidth: '1600px', width: '1600px' }}>
                                 <TrackingHeader title="🚨 กลุ่มค้างส่งการบ้าน" subtitle="รายชื่อพนักงานที่ทำข้อสอบผ่านแล้ว แต่ยังไม่ยอมส่งคลิปการบ้าน" color="red-dark" icon={Megaphone} />
                                 <TrackingTable data={globalTracking.missing} theme="red-dark" getCellColor={getCellColor} />
                                 <div className="mt-6 text-right font-bold text-slate-300 text-xs uppercase tracking-widest">Generated by Training Tracker System</div>
                             </div>
                          </TrackingCard>
                        </div>
                    )}
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* ======================= MENU 2 ======================= */}
        {currentScreen === 'menu2' && (
          <div className="animate-fade-in space-y-6">
            <div className="bg-white rounded-3xl shadow-xl border border-slate-200 overflow-hidden relative">
                <div className="absolute top-0 left-0 w-full h-2 bg-gradient-to-r from-indigo-400 to-purple-500"></div>
                <div className="bg-gradient-to-b from-indigo-50 to-white px-8 py-6 border-b border-indigo-100">
                    <h2 className="text-2xl font-black text-indigo-900 flex items-center">
                        <FileSpreadsheet className="h-7 w-7 text-indigo-600 mr-3" />
                        ตารางใส่ข้อมูล (เตรียมคอนเฟิร์มรายชื่อ)
                    </h2>
                </div>
                
                <div className="p-8 max-w-6xl mx-auto">
                    <div className="bg-blue-50 border border-blue-200 rounded-2xl p-6 mb-8 shadow-sm flex items-start">
                        <Info className="h-7 w-7 text-blue-600 mr-4 flex-shrink-0 mt-1" />
                        <div>
                            <h4 className="font-black text-blue-900 text-xl mb-2">คำแนะนำการวางข้อมูล (เริ่มวางที่ช่อง A1)</h4>
                            <ul className="list-disc list-inside text-blue-800 space-y-2 text-base font-medium">
                                <li><strong>แถวที่ 1-3:</strong> ข้อมูลหลักสูตร (ชื่อหลักสูตร, วันที่/ฝ่าย, สถานที่)</li>
                                <li><strong>แถวที่ 4 (หัวตาราง):</strong> <span className="bg-white px-2 py-1 rounded text-blue-700 border border-blue-200 font-mono text-sm shadow-sm">ARUNNINGID | EMP_NO | FNAME | LNAME | MPOSITION | MSTORE_ID | MSTORE_NAME | OPT1 | OPT2 | OPT3</span></li>
                                <li><strong>แถวที่ 5 เป็นต้นไป:</strong> ข้อมูลรายชื่อพนักงานทั้งหมด</li>
                                <li className="text-rose-600 font-bold mt-2">💡 วิธีวาง: คลิกที่ช่องตาราง A1 (ซ้ายบนสุด) แล้วกด <kbd className="bg-white border border-rose-200 px-2 py-1 rounded-md text-sm shadow-sm mx-1 text-rose-700">Ctrl</kbd> + <kbd className="bg-white border border-rose-200 px-2 py-1 rounded-md text-sm shadow-sm mx-1 text-rose-700">V</kbd> เพื่อวางข้อมูลทั้งหมดทับเทมเพลตนี้ได้เลยครับ</li>
                            </ul>
                        </div>
                    </div>
                    
                    <div className="border-2 border-indigo-200 rounded-xl overflow-hidden bg-slate-50 relative z-0 shadow-inner">
                        {menu2Grid.length === 0 ? (
                            <HotTable
                                ref={menu2InputRef}
                                data={menu2DemoTemplate}
                                colHeaders={true}
                                rowHeaders={true}
                                width="100%"
                                height="400"
                                licenseKey="non-commercial-and-evaluation"
                                contextMenu={true}
                                autoRowSize={true}
                                autoColumnSize={true}
                                className="custom-handsontable"
                                cells={function(row, col) {
                                    var cellProperties = {};
                                    if (row === 0 || row === 1 || row === 2) {
                                      cellProperties.className = 'htLeft htMiddle font-bold bg-indigo-50 text-indigo-900';
                                    }
                                    if (row === 3) {
                                      cellProperties.className = 'htCenter htMiddle font-black bg-slate-800 text-white';
                                    }
                                    return cellProperties;
                                }}
                            />
                        ) : (
                            <div className="max-h-80 overflow-auto bg-slate-50 p-4">
                                <div className="flex justify-between items-center mb-4 px-2 bg-white py-3 rounded-lg border border-green-200 shadow-sm">
                                    <span className="text-base font-black text-emerald-600 flex items-center"><CheckSquare className="w-5 h-5 mr-2"/> โหลดและประมวลผลข้อมูลสำเร็จแล้ว</span>
                                    <button onClick={() => { setMenu2Grid([]); setMenu2ParsedData([]); }} className="text-sm font-bold text-rose-500 hover:text-white hover:bg-rose-500 px-4 py-1.5 rounded-lg transition-colors border border-rose-200 hover:border-rose-500">ล้างข้อมูลเพื่อเริ่มใหม่</button>
                                </div>
                                <table className="w-full text-sm border-collapse bg-white shadow-sm rounded-lg overflow-hidden border border-slate-200">
                                    <tbody className="divide-y divide-slate-200">
                                        {menu2Grid.slice(0, 8).map((row, rIdx) => (
                                            <tr key={rIdx} className={rIdx < 2 ? "bg-slate-100 font-bold" : "hover:bg-slate-50"}>
                                                {row.map((cell, cIdx) => (
                                                    <td key={cIdx} className="border-x border-slate-200 px-3 py-2 truncate max-w-xs">{cell}</td>
                                                ))}
                                            </tr>
                                        ))}
                                        {menu2Grid.length > 8 && (
                                            <tr><td colSpan={menu2Grid[0].length} className="text-center text-indigo-400 font-bold py-4 bg-indigo-50/50">... ซ่อนข้อมูลอีก {menu2Grid.length - 8} แถว (แต่ระบบประมวลผลให้หมดแล้ว) ...</td></tr>
                                        )}
                                    </tbody>
                                </table>
                            </div>
                        )}
                    </div>

                    {menu2Grid.length === 0 && (
                        <div className="mt-8 flex justify-end border-t border-slate-100 pt-6">
                            <button onClick={processMenu2DataClick} className="bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 text-white px-10 py-4 rounded-xl font-black transition-all flex items-center shadow-lg hover:shadow-xl hover:-translate-y-1 text-lg">
                            <Save className="h-6 w-6 mr-3" /> ประมวลผลและสร้างรูปคอนเฟิร์ม
                            </button>
                        </div>
                    )}
                </div>
            </div>

            {menu2ParsedData.length > 0 && (
                <div className="space-y-8 animate-fade-in">
                    
                    <div className="bg-white rounded-2xl shadow-lg border border-slate-200 p-8">
                        <div className="flex justify-between items-center mb-6">
                            <h3 className="text-xl font-black text-slate-800 flex items-center border-l-4 border-indigo-500 pl-4"><Copy className="h-6 w-6 mr-3 text-indigo-600"/> ข้อความสำหรับก๊อปปี้ส่งไลน์ (แก้ไขได้)</h3>
                            <button onClick={copyToClipboard} className="bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 px-6 py-3 rounded-xl font-black text-sm flex items-center transition-colors shadow-sm">
                                <Copy className="h-5 w-5 mr-2" /> กดคัดลอกข้อความ
                            </button>
                        </div>
                        <textarea 
                            className="w-full h-48 p-6 bg-slate-50 border-2 border-slate-200 rounded-xl font-sans text-base focus:ring-4 focus:ring-indigo-500/20 focus:border-indigo-400 outline-none transition-all resize-none shadow-inner"
                            value={menu2CopyText}
                            onChange={(e) => setMenu2CopyText(e.target.value)}
                        ></textarea>
                    </div>

                    <div className="bg-white rounded-2xl shadow-lg border border-slate-200 p-8">
                        <div className="flex justify-between items-center mb-8 border-b-2 border-slate-100 pb-6">
                            <div>
                                <h3 className="text-2xl font-black text-slate-800 flex items-center"><Image className="h-7 w-7 mr-3 text-indigo-600"/> รูปตารางคอนเฟิร์มรายชื่อ (แยกตามกลุ่ม OPT3 ให้แล้ว)</h3>
                                <p className="text-base text-slate-500 mt-2 font-medium">ระบบจัดเรียงรายชื่อตามสาขาและรหัสให้เรียบร้อย พร้อมสำหรับแคปหน้าจอหรือดาวน์โหลด</p>
                            </div>
                            <button onClick={downloadMenu2AllImages} className="bg-gradient-to-r from-emerald-500 to-green-600 hover:from-emerald-600 hover:to-green-700 text-white px-8 py-4 rounded-xl font-black flex items-center transition-all shadow-lg hover:shadow-xl hover:-translate-y-1">
                                <Download className="h-5 w-5 mr-2" /> โหลดรูปทุกกลุ่มพร้อมกัน
                            </button>
                        </div>

                        <div className="space-y-16">
                            {Object.keys(menu2Groups).sort().map((opt3Name, idx) => {
                                const groupData = menu2Groups[opt3Name];
                                return (
                                    <div key={idx} className="border-2 border-slate-200 rounded-2xl overflow-hidden bg-slate-50 p-6 relative shadow-sm">
                                        <div className="flex justify-between items-center mb-6 px-2">
                                            <span className="font-black text-xl text-indigo-900 bg-indigo-100 px-4 py-2 rounded-lg border border-indigo-200 shadow-sm">กลุ่มเป้าหมาย (OPT3): {opt3Name} <span className="text-slate-500 ml-2 text-base">({groupData.length} คน)</span></span>
                                            <button onClick={() => handleDownloadImage(`confirm-report-${idx}`, `คอนเฟิร์มรายชื่อ_${opt3Name}`)} className="text-sm bg-white border-2 border-slate-300 px-5 py-2.5 rounded-xl font-black text-slate-700 hover:bg-slate-800 hover:text-white hover:border-slate-800 transition-all shadow-sm flex items-center">
                                                <Download className="w-4 h-4 mr-2"/> ดาวน์โหลดรูปกลุ่มนี้
                                            </button>
                                        </div>
                                        
                                        <div className="overflow-x-auto bg-white border border-slate-300 shadow-lg rounded-xl mx-auto">
                                            {/* ===== ส่วนนี้คือรูปที่จะถูกดาวน์โหลดออกไป ===== */}
                                            <div id={`confirm-report-${idx}`} className="p-12 bg-white relative" style={{ minWidth: '1200px', width: '1200px' }}>
                                                {/* ตกแต่งพื้นหลังรูป */}
                                                <div className="absolute top-0 right-0 w-64 h-64 bg-indigo-50 rounded-bl-full -z-0 opacity-50"></div>
                                                
                                                <div className="mb-10 border-b-4 border-indigo-500 pb-6 relative z-10">
                                                    <h1 className="text-5xl font-black text-slate-800 mb-6 tracking-tight leading-tight">{menu2HeaderInfo.course}</h1>
                                                    <div className="flex justify-between items-end">
                                                        <div className="text-2xl font-bold text-slate-600 space-y-3">
                                                            <p className="flex items-center"><Clock className="w-6 h-6 mr-3 text-indigo-500"/> {menu2HeaderInfo.generationInfo}</p>
                                                            <p className="flex items-center"><Store className="w-6 h-6 mr-3 text-indigo-500"/> สถานที่: {menu2HeaderInfo.location}</p>
                                                            <div className="inline-block mt-4 bg-gradient-to-r from-indigo-100 to-blue-50 border border-indigo-200 text-indigo-900 px-6 py-2.5 rounded-xl text-xl font-black shadow-sm">
                                                                กลุ่มเป้าหมาย (ฝ่าย): {opt3Name}
                                                            </div>
                                                        </div>
                                                        <div className="text-right">
                                                            <div className="bg-gradient-to-r from-indigo-600 to-blue-600 text-white px-8 py-4 rounded-2xl font-black text-2xl inline-block shadow-lg">
                                                                ตรวจสอบรายชื่อเข้ารับการอบรม
                                                            </div>
                                                        </div>
                                                    </div>
                                                </div>

                                                <table className="w-full text-base border-collapse border-2 border-slate-300 font-sans table-fixed relative z-10 shadow-sm">
                                                    <thead>
                                                        <tr className="bg-slate-800 text-white shadow-md">
                                                            <th className="border border-slate-400 px-3 py-4 w-16 text-center font-bold">ลำดับ</th>
                                                            <th className="border border-slate-400 px-3 py-4 w-32 text-center font-bold">รหัสพนักงาน</th>
                                                            <th className="border border-slate-400 px-4 py-4 text-left font-bold">ชื่อ-นามสกุล</th>
                                                            <th className="border border-slate-400 px-4 py-4 w-48 text-left font-bold">ตำแหน่ง</th>
                                                            <th className="border border-slate-400 px-3 py-4 w-28 text-center font-bold">รหัสสาขา</th>
                                                            <th className="border border-slate-400 px-4 py-4 w-64 text-left font-bold">ชื่อสาขา</th>
                                                            <th className="border border-slate-400 px-3 py-4 w-32 text-center font-bold text-indigo-200">OPT1</th>
                                                            <th className="border border-slate-400 px-3 py-4 w-32 text-center font-bold text-blue-200">เขต (OPT2)</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody className="bg-white">
                                                        {groupData.map((item, rowIdx) => {
                                                            const prevItem = rowIdx > 0 ? groupData[rowIdx - 1] : null;
                                                            const currentGroupKey = `${item['OPT2'] || ''}`;
                                                            const prevGroupKey = prevItem ? `${prevItem['OPT2'] || ''}` : null;
                                                            const isNewGroup = currentGroupKey !== prevGroupKey;

                                                            return (
                                                                <React.Fragment key={rowIdx}>
                                                                    {isNewGroup && (
                                                                        <tr className="bg-indigo-50 text-indigo-900 border-y-2 border-slate-300">
                                                                            <td colSpan="8" className="border-x border-slate-300 px-6 py-4 text-left font-black text-xl">
                                                                                <div className="flex items-center"><Layers className="w-5 h-5 mr-3"/> เขตพื้นที่: {item['OPT2'] || 'ไม่ระบุ'}</div>
                                                                            </td>
                                                                        </tr>
                                                                    )}
                                                                    <tr className={`text-slate-800 hover:bg-slate-50 transition-colors border-b border-slate-200 ${rowIdx % 2 === 0 ? 'bg-white' : 'bg-slate-50/50'}`}>
                                                                        <td className="border-x border-slate-300 px-3 py-3 text-center font-bold text-slate-400">{rowIdx + 1}</td>
                                                                        <td className="border-x border-slate-300 px-3 py-3 text-center font-mono font-bold text-slate-600">{item['EMP_NO']}</td>
                                                                        <td className="border-x border-slate-300 px-4 py-3 text-left font-black text-lg">{item['FNAME']} {item['LNAME']}</td>
                                                                        <td className="border-x border-slate-300 px-4 py-3 text-left text-sm font-bold text-slate-500 truncate">{item['MPOSITION']}</td>
                                                                        <td className="border-x border-slate-300 px-3 py-3 text-center font-bold">{item['MSTORE_ID']}</td>
                                                                        <td className="border-x border-slate-300 px-4 py-3 text-left text-sm font-bold text-slate-700 truncate">{item['MSTORE_NAME']}</td>
                                                                        <td className="border-x border-slate-300 px-3 py-3 text-center font-black text-indigo-600">{item['OPT1']}</td>
                                                                        <td className="border-x border-slate-300 px-3 py-3 text-center font-bold text-slate-600">{item['OPT2']}</td>
                                                                    </tr>
                                                                </React.Fragment>
                                                            );
                                                        })}
                                                    </tbody>
                                                </table>
                                                <div className="mt-8 text-right font-black text-slate-300 text-sm uppercase tracking-widest relative z-10">Generated by Training Tracker System</div>
                                            </div>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    </div>

                </div>
            )}
          </div>
        )}

        {/* ======================= MENU 3 ======================= */}
        {currentScreen === 'menu3' && (
          <div className="animate-fade-in space-y-6">
            <div className="bg-white rounded-3xl shadow-xl border border-slate-200 overflow-hidden relative">
                <div className="absolute top-0 left-0 w-full h-2 bg-gradient-to-r from-emerald-400 to-green-500"></div>
                <div className="bg-gradient-to-b from-emerald-50 to-white px-8 py-6 border-b border-emerald-100 flex items-center">
                    <BookOpen className="h-7 w-7 text-emerald-600 mr-3" />
                    <h2 className="text-2xl font-black text-emerald-900">สรุปสถานะการเรียน All Learning (แบบตาราง Spreadsheet)</h2>
                </div>
                <div className="p-10">
                    <div className="flex items-center justify-center w-full max-w-4xl mx-auto">
                        <label className="flex flex-col items-center justify-center w-full h-48 border-4 border-emerald-200 border-dashed rounded-3xl cursor-pointer bg-emerald-50 hover:bg-emerald-100 hover:border-emerald-400 transition-all shadow-sm group">
                            <div className="flex flex-col items-center justify-center pt-5 pb-6">
                                <div className="bg-white p-4 rounded-full shadow-sm mb-4 group-hover:scale-110 transition-transform"><Upload className="w-10 h-10 text-emerald-500" /></div>
                                <p className="mb-2 text-lg text-emerald-800"><span className="font-black">คลิกที่นี่เพื่ออัปโหลดไฟล์</span> Excel หรือ CSV ที่ได้จากระบบ All Learning</p>
                                <p className="text-sm font-bold text-emerald-600/70">{menu3FileName ? `ไฟล์ปัจจุบัน: ${menu3FileName}` : "(ระบบจะดึงเฉพาะข้อมูลสรุปที่จำเป็นมาทำตารางให้สวยงาม)"}</p>
                            </div>
                            <input type="file" className="hidden" accept=".xlsx, .xls, .csv" onChange={handleMenu3FileUpload} />
                        </label>
                    </div>
                </div>
            </div>

            {menu3Data && (
              <div className="bg-white rounded-3xl shadow-xl border border-slate-200 p-8">
                  <div className="flex justify-between items-center mb-8 border-b-2 border-slate-100 pb-6">
                      <div>
                          <h3 className="text-2xl font-black text-slate-800 flex items-center">
                            <ClipboardList className="h-7 w-7 mr-3 text-emerald-600"/> ตารางสรุปผล (คลิกแก้ไขได้เหมือน Excel)
                          </h3>
                          <div className="bg-blue-50 text-blue-800 px-4 py-2 rounded-lg mt-3 inline-flex items-center text-sm font-bold border border-blue-200">
                            <Info className="w-4 h-4 mr-2"/> ทริค: คลุมดำเซลล์ที่ต้องการ แล้วคลิกขวาเลือก "สาดสีไฮไลท์" ได้เลย
                          </div>
                      </div>
                      <button onClick={() => handleDownloadImage('all-learning-report', 'สรุป_All_Learning')} className="bg-gradient-to-r from-emerald-500 to-green-600 hover:from-emerald-600 hover:to-green-700 text-white px-8 py-4 rounded-xl font-black flex items-center transition-all shadow-lg hover:shadow-xl hover:-translate-y-1">
                          <Download className="h-5 w-5 mr-2" /> บันทึกเป็นรูปภาพตาราง
                      </button>
                  </div>

                  <div className="overflow-x-auto bg-slate-100 border-2 border-slate-300 shadow-inner mx-auto p-4 rounded-2xl w-full">
                      <div id="all-learning-report" className="p-10 bg-white mx-auto shadow-sm rounded-xl border border-slate-200" style={{ width: 'max-content', minWidth: '100%' }}>
                          
                          <div className="mb-8 text-center pb-6 border-b-2 border-slate-100">
                              <h1 className="text-4xl font-black text-slate-800" style={{ fontFamily: 'Sarabun, sans-serif' }}>ตารางรายงานสรุปสถานะการเรียน</h1>
                          </div>

                          {/* Container สำหรับตาราง Handsontable */}
                          <div ref={hotContainerRef} className="border border-slate-300 shadow-sm rounded-lg overflow-hidden custom-handsontable"></div>

                          <div className="mt-8 flex justify-between items-center text-slate-400 font-bold text-sm uppercase tracking-widest">
                              <span>Generated by Training Tracker System</span>
                              <span>อัปเดตข้อมูลล่าสุด: {new Date().toLocaleDateString('th-TH')}</span>
                          </div>
                      </div>
                  </div>
              </div>
            )}
          </div>
        )}

      </main>

      {/* Global CSS for overriding Handsontable and Upgrading UI */}
      <style dangerouslySetInnerHTML={{__html: `
        /* 1. แก้ปัญหา Scrollbar หายในเมนู 2 (สำคัญมาก) */
        .custom-handsontable .ht_master .wtHolder { 
            overflow: auto !important; 
        }
        
        /* 2. ปรับแต่งหน้าตาตารางให้ดู Modern & Clean */
        .custom-handsontable .handsontable th {
            background-color: #f1f5f9;
            color: #1e293b;
            font-weight: 800;
            border-color: #cbd5e1;
            padding: 12px 8px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            font-size: 13px;
        }
        .custom-handsontable .handsontable td {
            border-color: #e2e8f0;
            padding: 8px 10px;
            vertical-align: middle;
        }
        .custom-handsontable .handsontable .htCore {
            font-family: 'Sarabun', -apple-system, sans-serif;
            font-size: 15px;
        }
        
        /* 3. ทำให้เซลล์ที่กำลังแก้ไข (Active Cell) ดูโดดเด่น */
        .handsontable .area {
            background-color: rgba(99, 102, 241, 0.1) !important;
        }
        .handsontable .wtBorder.current {
            background-color: #4f46e5 !important;
        }
        
        /* 4. ปรับ Scrollbar ให้สวยงาม (Custom Scrollbar) */
        ::-webkit-scrollbar {
            width: 8px;
            height: 8px;
        }
        ::-webkit-scrollbar-track {
            background: #f1f5f9; 
            border-radius: 10px;
        }
        ::-webkit-scrollbar-thumb {
            background: #cbd5e1; 
            border-radius: 10px;
        }
        ::-webkit-scrollbar-thumb:hover {
            background: #94a3b8; 
        }
      `}} />
    </div>
  );
};

export default App;