import React, { useState, useEffect, useRef } from "react";
import { motion, AnimatePresence } from "motion/react";
import * as XLSX from "xlsx";
import { 
  Check, 
  AlertTriangle, 
  UploadCloud, 
  Download, 
  Plus, 
  Trash2, 
  RefreshCw, 
  FileSpreadsheet, 
  FileText, 
  Clock, 
  Calendar, 
  ArrowRight, 
  Sparkles, 
  History, 
  Info, 
  CheckCircle, 
  FileDown, 
  ChevronRight, 
  AlertCircle,
  HelpCircle,
  BookOpen,
  Settings,
  Brain,
  Copy
} from "lucide-react";
import { PARAMETERS, DEMO_EXCEL_DATA, RUBRIC_TEMPLATE_CSV } from "./data";
import { Parameter, HourlyRecord, AIParsedParameter, AIParsedResponse, LearnedMapping, AIParsedHourlyReport } from "./types";

const BOOKMARKLET_CODE = `javascript:(function(){
  if (navigator.clipboard && navigator.clipboard.readText) {
    navigator.clipboard.readText().then(text => {
      autofill(text);
    }).catch(err => {
      showPrompt();
    });
  } else {
    showPrompt();
  }

  function showPrompt() {
    const text = prompt("PULP PORTAL AUTOFILL\\n\\nCould not read clipboard automatically (due to insecure HTTP or browser blocks).\\n\\nPlease paste the Quality Data Payload here:");
    if (text) {
      autofill(text);
    }
  }

  function autofill(text) {
    try {
      if (!text) {
        throw new Error("Clipboard is empty.");
      }
      const cleanTxt = text.trim();
      if (cleanTxt.includes("PULP PORTAL") || cleanTxt.includes("autofill") || !cleanTxt.includes("parameters")) {
        throw new Error("⚠️ Clipboard contains the Bookmarklet setup code instead of the Quality Data Payload.\\n\\nTo fix this:\\n1. Go back to your Pulp Quality App.\\n2. Click 'Copy Portal Autofill Payload' (or click an hour button) to copy actual data.\\n3. Return here and click your Bookmarklet again!");
      }
      const jsonStart = text.indexOf('{');
      const jsonEnd = text.lastIndexOf('}');
      if (jsonStart === -1 || jsonEnd === -1) {
        throw new Error("No valid data payload found. Please click 'Copy Portal Payload' in your Pulp Portal first.");
      }
      const jsonStr = text.substring(jsonStart, jsonEnd + 1);
      const data = JSON.parse(jsonStr);
      if(!data || !data.parameters) {
        throw new Error("Payload is missing parameter results.");
      }
      
      const params = data.parameters;
      const metadata = data.metadata || {};
      const rows = Array.from(document.querySelectorAll("tr"));
      
      const allTds = Array.from(document.querySelectorAll("td"));
      allTds.forEach(td => {
        const txt = td.innerText.trim().toLowerCase();
        if (txt.includes("processor")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.processor) {
            select.value = metadata.processor;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
        if (txt.includes("date & time") || txt.includes("date &amp; time")) {
          const input = td.nextElementSibling?.querySelector("input") || td.parentElement?.querySelector("input");
          if (input && metadata.dateTime) {
            input.value = metadata.dateTime;
            input.dispatchEvent(new Event('change', { bubbles: true }));
            input.dispatchEvent(new Event('input', { bubbles: true }));
          }
        }
        if (txt.includes("packaging type")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.packagingType) {
            select.value = metadata.packagingType;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
        if (txt.includes("material type")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.materialType) {
            select.value = metadata.materialType;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
      });

      const inputRows = rows.filter(row => {
        const cells = row.querySelectorAll("td");
        if (cells.length >= 7) {
          const resIn = cells[5]?.querySelector("input");
          const remIn = cells[6]?.querySelector("input");
          return resIn || remIn;
        }
        return false;
      });

      if (inputRows.length === 0) {
        alert("Pulp Portal Autofiller:\\n\\nNo parameter inputs found.\\nMake sure you are logged in and viewing the 'Online Testing (QA)' page on the Parle Agro portal.");
        return;
      }

      let count = 0;
      inputRows.forEach((row, rowIndex) => {
        const cells = row.querySelectorAll("td");
        // Replace multiple whitespaces and newlines with a single space to handle wrapped elements
        const rawName = cells[0].innerText.replace(/\\s+/g, ' ').trim().toLowerCase();
        
        let matchedId = null;
        
        matchedId = Object.keys(params).find(id => {
          const stdName = params[id].name.toLowerCase();
          return rawName === stdName || rawName.startsWith(stdName) || stdName.startsWith(rawName);
        });

        if (!matchedId) {
          matchedId = Object.keys(params).find(id => {
            const stdName = params[id].name.toLowerCase();
            return rawName.includes(stdName) || stdName.includes(rawName);
          });
        }

        if (!matchedId) {
          let maxScore = 0;
          let bestId = null;
          Object.keys(params).forEach(id => {
            const stdName = params[id].name.toLowerCase();
            // Filter out generic words
            const stdWords = stdName.replace(/[^a-z0-9 ]/g, '').split(' ').filter(w => w.length > 2 && w !== "temp" && w !== "pulp" && w !== "value" && w !== "degree" && w !== "unit" && w !== "of" && w !== "and" && w !== "zone");
            const rawWords = rawName.replace(/[^a-z0-9 ]/g, '').split(' ').filter(w => w.length > 2 && w !== "temp" && w !== "pulp" && w !== "value" && w !== "degree" && w !== "unit" && w !== "of" && w !== "and" && w !== "zone");
            
            const common = stdWords.filter(w => rawWords.includes(w));
            if (common.length > maxScore) {
              maxScore = common.length;
              bestId = id;
            }
          });
          if (maxScore > 0) {
            matchedId = bestId;
          }
        }

        if (!matchedId && inputRows.length === 17) {
          const paramKeys = Object.keys(params);
          matchedId = paramKeys[rowIndex];
        }

        if (matchedId) {
          const entry = params[matchedId];
          const resultInput = cells[5]?.querySelector("input");
          const remarkInput = cells[6]?.querySelector("input");
          
          if (resultInput && entry.value !== undefined && entry.value !== "") {
            resultInput.value = entry.value;
            resultInput.dispatchEvent(new Event('input', { bubbles: true }));
            resultInput.dispatchEvent(new Event('change', { bubbles: true }));
            count++;
          }
          if (remarkInput && entry.remark !== undefined && entry.remark !== "") {
            remarkInput.value = entry.remark;
            remarkInput.dispatchEvent(new Event('input', { bubbles: true }));
            remarkInput.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
      });

      alert("🎉 Success!\\n\\nAutomatically filled " + count + " parameters onto Parle Agro Portal!\\nPlease double-check the values and submit.");
    } catch(e) {
      alert("❌ Autofill Error:\\n\\n" + e.message);
    }
  }
})();`;

const TAMPERMONKEY_SCRIPT = `// ==UserScript==
// @name         Parle Agro Pulp Portal Autofill Tool
// @namespace    http://tampermonkey.net/
// @version      1.4
// @description  Adds a floating "⚡ Autofill" button to Parle Agro portals for 100% reliable instant filling (Bypasses all CSP & Chrome limitations)
// @author       Pulp Quality App
// @match        <all_urls>
// @include      *
// @grant        none
// ==/UserScript==

(function() {
  'use strict';

  // Check URL immediately at load time (100% reliable, doesn't fail on dynamically loaded SPAs or empty body state)
  const url = window.location.href.toLowerCase();
  const isTargetPage = url.includes("parle") || 
                       url.includes("agro") || 
                       url.includes("192.168") || 
                       url.includes("10.") || 
                       url.includes("172.") || 
                       url.includes("localhost") || 
                       url.includes("127.0.0.1") || 
                       url.includes("portal") || 
                       url.includes("qa") || 
                       url.includes("test") ||
                       url.includes("testing");
                      
  if (!isTargetPage) return;

  // Create floating button
  const btn = document.createElement("button");
  btn.innerHTML = "⚡ Autofill Quality Data";
  btn.style.position = "fixed";
  btn.style.bottom = "20px";
  btn.style.right = "20px";
  btn.style.zIndex = "999999";
  btn.style.padding = "14px 22px";
  btn.style.backgroundColor = "#fbbf24"; // amber-400
  btn.style.color = "#020617"; // slate-950
  btn.style.border = "3px solid #b45309"; // amber-700
  btn.style.borderRadius = "14px";
  btn.style.fontWeight = "900";
  btn.style.fontSize = "13px";
  btn.style.cursor = "pointer";
  btn.style.boxShadow = "0 20px 25px -5px rgba(0, 0, 0, 0.4), 0 10px 10px -5px rgba(0, 0, 0, 0.4)";
  btn.style.transition = "all 0.15s ease-in-out";
  btn.style.fontFamily = "system-ui, -apple-system, sans-serif";
  btn.style.textTransform = "uppercase";
  btn.style.letterSpacing = "0.5px";
  btn.style.outline = "none";
  
  btn.onmouseover = () => {
    btn.style.transform = "translateY(-4px) scale(1.04)";
    btn.style.backgroundColor = "#f59e0b"; // amber-500
    btn.style.boxShadow = "0 25px 30px -5px rgba(0, 0, 0, 0.5), 0 15px 15px -5px rgba(0, 0, 0, 0.5)";
  };
  btn.onmouseout = () => {
    btn.style.transform = "translateY(0) scale(1)";
    btn.style.backgroundColor = "#fbbf24";
    btn.style.boxShadow = "0 20px 25px -5px rgba(0, 0, 0, 0.4), 0 10px 10px -5px rgba(0, 0, 0, 0.4)";
  };

  btn.onclick = async () => {
    if (navigator.clipboard && navigator.clipboard.readText) {
      try {
        const text = await navigator.clipboard.readText();
        autofill(text);
      } catch (err) {
        showPrompt();
      }
    } else {
      showPrompt();
    }
  };

  // Wait for body to be available if executing too early
  if (document.body) {
    document.body.appendChild(btn);
  } else {
    document.addEventListener("DOMContentLoaded", () => {
      document.body.appendChild(btn);
    });
  }

  function showPrompt() {
    const text = prompt("PULP PORTAL AUTOFILL\\n\\nCould not read clipboard automatically. Please paste the Quality Data Payload here:");
    if (text) {
      autofill(text);
    }
  }

  function autofill(text) {
    try {
      if (!text) {
        throw new Error("Clipboard/input is empty.");
      }
      const cleanTxt = text.trim();
      if (cleanTxt.includes("PULP PORTAL") || cleanTxt.includes("autofill") || !cleanTxt.includes("parameters")) {
        throw new Error("⚠️ You have copied the Bookmarklet setup code instead of actual data.\\n\\nTo fix this:\\n1. Go back to your Pulp Quality App.\\n2. Click 'Copy Portal Autofill Payload' (or click an hour button) to copy actual data.\\n3. Return here and click Autofill again!");
      }
      const jsonStart = text.indexOf('{');
      const jsonEnd = text.lastIndexOf('}');
      if (jsonStart === -1 || jsonEnd === -1) {
        throw new Error("No valid data payload found. Please click 'Copy Portal Payload' in your Pulp Quality App first.");
      }
      const jsonStr = text.substring(jsonStart, jsonEnd + 1);
      const data = JSON.parse(jsonStr);
      if(!data || !data.parameters) {
        throw new Error("Payload is missing parameter results.");
      }
      
      const params = data.parameters;
      const metadata = data.metadata || {};
      const rows = Array.from(document.querySelectorAll("tr"));
      
      const allTds = Array.from(document.querySelectorAll("td"));
      allTds.forEach(td => {
        const txt = td.innerText.trim().toLowerCase();
        if (txt.includes("processor")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.processor) {
            select.value = metadata.processor;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
        if (txt.includes("date & time") || txt.includes("date &amp; time")) {
          const input = td.nextElementSibling?.querySelector("input") || td.parentElement?.querySelector("input");
          if (input && metadata.dateTime) {
            input.value = metadata.dateTime;
            input.dispatchEvent(new Event('change', { bubbles: true }));
            input.dispatchEvent(new Event('input', { bubbles: true }));
          }
        }
        if (txt.includes("packaging type")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.packagingType) {
            select.value = metadata.packagingType;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
        if (txt.includes("material type")) {
          const select = td.nextElementSibling?.querySelector("select") || td.parentElement?.querySelector("select");
          if (select && metadata.materialType) {
            select.value = metadata.materialType;
            select.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
      });

      const inputRows = rows.filter(row => {
        const cells = row.querySelectorAll("td");
        if (cells.length >= 7) {
          const resIn = cells[5]?.querySelector("input");
          const remIn = cells[6]?.querySelector("input");
          return resIn || remIn;
        }
        return false;
      });

      if (inputRows.length === 0) {
        alert("Pulp Portal Autofiller:\\n\\nNo parameter inputs found.\\nMake sure you are logged in and viewing the 'Online Testing (QA)' page on the Parle Agro portal.");
        return;
      }

      let count = 0;
      inputRows.forEach((row, rowIndex) => {
        const cells = row.querySelectorAll("td");
        const rawName = cells[0].innerText.replace(/\\s+/g, ' ').trim().toLowerCase();
        
        let matchedId = null;
        
        matchedId = Object.keys(params).find(id => {
          const stdName = params[id].name.toLowerCase();
          return rawName === stdName || rawName.startsWith(stdName) || stdName.startsWith(rawName);
        });

        if (!matchedId) {
          matchedId = Object.keys(params).find(id => {
            const stdName = params[id].name.toLowerCase();
            return rawName.includes(stdName) || stdName.includes(rawName);
          });
        }

        if (!matchedId) {
          let maxScore = 0;
          let bestId = null;
          Object.keys(params).forEach(id => {
            const stdName = params[id].name.toLowerCase();
            const stdWords = stdName.replace(/[^a-z0-9 ]/g, '').split(' ').filter(w => w.length > 2 && w !== "temp" && w !== "pulp" && w !== "value" && w !== "degree" && w !== "unit" && w !== "of" && w !== "and" && w !== "zone");
            const rawWords = rawName.replace(/[^a-z0-9 ]/g, '').split(' ').filter(w => w.length > 2 && w !== "temp" && w !== "pulp" && w !== "value" && w !== "degree" && w !== "unit" && w !== "of" && w !== "and" && w !== "zone");
            
            const common = stdWords.filter(w => rawWords.includes(w));
            if (common.length > maxScore) {
              maxScore = common.length;
              bestId = id;
            }
          });
          if (maxScore > 0) {
            matchedId = bestId;
          }
        }

        if (!matchedId && inputRows.length === 17) {
          const paramKeys = Object.keys(params);
          matchedId = paramKeys[rowIndex];
        }

        if (matchedId) {
          const entry = params[matchedId];
          const resultInput = cells[5]?.querySelector("input");
          const remarkInput = cells[6]?.querySelector("input");
          
          if (resultInput && entry.value !== undefined && entry.value !== "") {
            resultInput.value = entry.value;
            resultInput.dispatchEvent(new Event('input', { bubbles: true }));
            resultInput.dispatchEvent(new Event('change', { bubbles: true }));
            count++;
          }
          if (remarkInput && entry.remark !== undefined && entry.remark !== "") {
            remarkInput.value = entry.remark;
            remarkInput.dispatchEvent(new Event('input', { bubbles: true }));
            remarkInput.dispatchEvent(new Event('change', { bubbles: true }));
          }
        }
      });

      alert("🎉 Success!\\n\\nAutomatically filled " + count + " parameters onto Parle Agro Portal!\\nPlease double-check the values and submit.");
    } catch(e) {
      alert("❌ Autofill Error:\\n\\n" + e.message);
    }
  }
})();`;

const copyTextToClipboard = async (text: string): Promise<boolean> => {
  if (navigator.clipboard && navigator.clipboard.writeText) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (err) {
      console.warn("navigator.clipboard.writeText failed, using fallback:", err);
    }
  }

  try {
    const textArea = document.createElement("textarea");
    textArea.value = text;
    textArea.style.position = "fixed";
    textArea.style.top = "0";
    textArea.style.left = "0";
    textArea.style.width = "2em";
    textArea.style.height = "2em";
    textArea.style.padding = "0";
    textArea.style.border = "none";
    textArea.style.outline = "none";
    textArea.style.boxShadow = "none";
    textArea.style.background = "transparent";
    document.body.appendChild(textArea);
    textArea.focus();
    textArea.select();
    const successful = document.execCommand("copy");
    document.body.removeChild(textArea);
    return !!successful;
  } catch (err) {
    console.error("Fallback execCommand copy failed:", err);
    return false;
  }
};

export default function App() {
  // Current date & hour defaults
  const getTodayDateString = () => {
    const today = new Date();
    const yyyy = today.getFullYear();
    const mm = String(today.getMonth() + 1).padStart(2, "0");
    const dd = String(today.getDate()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  };

  const getHourString = () => {
    const hours = new Date().getHours();
    return `${String(hours).padStart(2, "0")}:00`;
  };

  const formatToParleAgroDateTime = (dateStr: string, hourStr: string) => {
    if (!dateStr || !hourStr) return "";
    const parts = dateStr.split("-"); // yyyy-mm-dd
    if (parts.length !== 3) return "";
    const year = parts[0];
    const monthIdx = parseInt(parts[1], 10) - 1;
    const day = parts[2];
    
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const monthName = months[monthIdx] || "Jun";
    
    return `${day}-${monthName.toLowerCase()}-${year} ${hourStr}`;
  };

  const handleCopyAutofillPayload = () => {
    const formattedDateTime = formatToParleAgroDateTime(selectedDate, selectedHour);
    const payload = {
      metadata: {
        processor: portalProcessor,
        dateTime: formattedDateTime,
        packagingType: portalPackagingType,
        materialType: portalMaterialType
      },
      parameters: {} as { [paramId: string]: { name: string; value: string; remark: string } }
    };

    PARAMETERS.forEach(p => {
      payload.parameters[p.id] = {
        name: p.name,
        value: formData[p.id].result,
        remark: formData[p.id].remark
      };
    });

    executeCopy(JSON.stringify(payload), "Quality Data Payload", "🚀 Quality Data Payload Copied! Switch to your Parle Agro tab and click your bookmarklet to autofill!");
  };

  // State Variables
  const [selectedDate, setSelectedDate] = useState<string>(getTodayDateString());
  const [selectedHour, setSelectedHour] = useState<string>(getHourString());
  const [activeTab, setActiveTab] = useState<"import" | "assistant" | "rubrics" | "autofill">("import");

  // Parle Agro Portal Replication States
  const [portalProcessor, setPortalProcessor] = useState<string>("ABC Foods - Line 1");
  const [portalPackagingType, setPortalPackagingType] = useState<string>("Aseptic Bag");
  const [portalMaterialType, setPortalMaterialType] = useState<string>("TMP 21.7 deg brix");
  
  const [formData, setFormData] = useState<{ [paramId: string]: { result: string; remark: string } }>(() => {
    const initial: { [paramId: string]: { result: string; remark: string } } = {};
    PARAMETERS.forEach(p => {
      initial[p.id] = { result: "", remark: "" };
    });
    return initial;
  });

  const [rawPasteText, setRawPasteText] = useState<string>("");
  const [isParsing, setIsParsing] = useState<boolean>(false);
  const [history, setHistory] = useState<HourlyRecord[]>([]);
  const [isMappingModalOpen, setIsMappingModalOpen] = useState<boolean>(false);
  const [parsedResult, setParsedResult] = useState<AIParsedParameter[]>([]);
  
  // Loaded multi-hour parsed spreadsheet reports
  const [parsedHourlyReports, setParsedHourlyReports] = useState<AIParsedHourlyReport[]>(() => {
    const saved = localStorage.getItem("pulp_quality_parsed_hourly_reports");
    try {
      return saved ? JSON.parse(saved) : [];
    } catch (_) {
      return [];
    }
  });
  
  // Custom Learned Mappings State
  const [customMappings, setCustomMappings] = useState<LearnedMapping[]>(() => {
    const saved = localStorage.getItem("pulp_quality_custom_mappings");
    return saved ? JSON.parse(saved) : [];
  });

  // Manual Mapping Creator State
  const [selectedPortalId, setSelectedPortalId] = useState<string>(PARAMETERS[0].id);
  const [userHeaderInput, setUserHeaderInput] = useState<string>("");

  // Alignment Modal Draft State for Review & Validation
  const [modalDraftValues, setModalDraftValues] = useState<{
    [paramId: string]: {
      value: string;
      remark: string;
      shouldImport: boolean;
      originalKey: string;
      matchConfidence: string;
    }
  }>({});
  
  // Notification States
  const [notification, setNotification] = useState<{ type: "success" | "error" | "info"; message: string } | null>(null);

  // Install Modal States
  const [isInstallModalOpen, setIsInstallModalOpen] = useState<boolean>(false);
  const [installCopySuccess, setInstallCopySuccess] = useState<boolean>(false);
  const [isInIframe, setIsInIframe] = useState<boolean>(false);
  const [fallbackCopyText, setFallbackCopyText] = useState<string | null>(null);
  const [fallbackCopyTitle, setFallbackCopyTitle] = useState<string>("");

  useEffect(() => {
    try {
      setIsInIframe(window.self !== window.top);
    } catch (e) {
      setIsInIframe(true);
    }
  }, []);

  const executeCopy = async (text: string, title: string, successMsg: string): Promise<boolean> => {
    const success = await copyTextToClipboard(text);
    if (success) {
      setNotification({ type: "success", message: successMsg });
      setInstallCopySuccess(true);
    } else {
      setFallbackCopyText(text);
      setFallbackCopyTitle(title);
      setInstallCopySuccess(false);
      setNotification({
        type: "error",
        message: `⚠️ Clipboard blocked inside preview frame. Opened manual copy helper for ${title}!`
      });
    }
    return success;
  };

  // Automatically trace and sync data from Excel when selected hour or date changes
  useEffect(() => {
    if (parsedHourlyReports && parsedHourlyReports.length > 0) {
      // Normalize hour strings for reliable matching (e.g., "01:00" or "1:00" -> "01:00")
      const normalizeHour = (h: string) => {
        if (!h) return "";
        const clean = h.trim();
        const parts = clean.split(":");
        if (parts.length > 0) {
          const hr = parseInt(parts[0], 10);
          if (!isNaN(hr)) {
            return `${String(hr).padStart(2, "0")}:00`;
          }
        }
        return clean;
      };

      const targetHourNorm = normalizeHour(selectedHour);
      const match = parsedHourlyReports.find(r => normalizeHour(r.hour) === targetHourNorm);

      if (match) {
        // Update active form values
        setFormData(prev => {
          const nextForm = { ...prev };
          PARAMETERS.forEach(p => {
            const paramMatch = match.parameters.find(pm => pm.id === p.id);
            if (paramMatch) {
              nextForm[p.id] = {
                result: paramMatch.value || "",
                remark: paramMatch.remark || ""
              };
            }
          });
          return nextForm;
        });

        // Generate and copy the payload
        const formattedDateTime = formatToParleAgroDateTime(selectedDate, selectedHour);
        const payload = {
          metadata: {
            processor: portalProcessor,
            dateTime: formattedDateTime,
            packagingType: portalPackagingType,
            materialType: portalMaterialType
          },
          parameters: {} as { [paramId: string]: { name: string; value: string; remark: string } }
        };

        PARAMETERS.forEach(p => {
          const paramMatch = match.parameters.find(pm => pm.id === p.id);
          payload.parameters[p.id] = {
            name: p.name,
            value: paramMatch?.value || "",
            remark: paramMatch?.remark || ""
          };
        });

        copyTextToClipboard(JSON.stringify(payload)).then((success) => {
          if (success) {
            setNotification({
              type: "success",
              message: `⚡ Excel Auto-Synced: Loaded ${selectedHour} data & copied Portal Payload to Clipboard! Open Parle Agro and use your Bookmarklet.`
            });
          }
        });
      }
    }
  }, [selectedHour, selectedDate, parsedHourlyReports, portalProcessor, portalPackagingType, portalMaterialType]);

  // Initialize history log from localStorage on load
  useEffect(() => {
    const saved = localStorage.getItem("pulp_quality_logs");
    if (saved) {
      try {
        setHistory(JSON.parse(saved));
      } catch (e) {
        console.error("Failed to parse history log from localStorage", e);
      }
    }
  }, []);

  // Auto-dismiss notifications
  useEffect(() => {
    if (notification) {
      const timer = setTimeout(() => {
        setNotification(null);
      }, 5000);
      return () => clearTimeout(timer);
    }
  }, [notification]);

  // Persist history helper
  const saveHistoryLogs = (newHistory: HourlyRecord[]) => {
    setHistory(newHistory);
    localStorage.setItem("pulp_quality_logs", JSON.stringify(newHistory));
  };

  // Automated Data Validation Rule Engine
  const getValidation = (id: string, result: string) => {
    if (!result || result.trim() === "") {
      return { isValid: false, isMissing: true, error: "Empty result field" };
    }

    const param = PARAMETERS.find(p => p.id === id);
    if (!param) return { isValid: true, isMissing: false };

    // Categorical (Flavour, Colour, Taste) parameters (where min=0, max=0)
    if (param.min === 0 && param.max === 0) {
      return { isValid: true, isMissing: false };
    }

    // Numerical parameters
    const val = parseFloat(result);
    if (isNaN(val)) {
      return { isValid: false, isMissing: false, error: "Must be a valid number" };
    }

    if (val < param.min || val > param.max) {
      return { 
        isValid: false, 
        isMissing: false, 
        error: `Value (${val}) is outside critical limits [${param.min} - ${param.max}]` 
      };
    }

    return { isValid: true, isMissing: false };
  };

  // Initialize Modal draft values and evaluate initial validation rules
  useEffect(() => {
    if (isMappingModalOpen && parsedResult.length > 0) {
      const initialDraft: {
        [paramId: string]: {
          value: string;
          remark: string;
          shouldImport: boolean;
          originalKey: string;
          matchConfidence: string;
        }
      } = {};

      PARAMETERS.forEach(p => {
        const parsedMatch = parsedResult.find(pr => pr.id === p.id);
        const val = parsedMatch?.value !== undefined && parsedMatch?.value !== null ? parsedMatch.value : "";
        const rem = parsedMatch?.remark || "";
        const oKey = parsedMatch?.originalKey || "";
        const conf = parsedMatch?.matchConfidence || "none";

        const valStatus = getValidation(p.id, val);
        
        // AUTOMATED RULE: Flag invalid or empty results. Uncheck 'shouldImport' so they are not auto-populated!
        const isValid = valStatus.isValid;
        const hasVal = val.trim() !== "";

        initialDraft[p.id] = {
          value: val,
          remark: rem,
          shouldImport: hasVal && isValid, // Turn OFF auto-populate by default if validation fails
          originalKey: oKey,
          matchConfidence: conf
        };
      });

      setModalDraftValues(initialDraft);
    }
  }, [isMappingModalOpen, parsedResult]);

  // Edit draft details directly in the Review Modal
  const handleModalValueChange = (paramId: string, field: "value" | "remark" | "originalKey", newValue: string) => {
    setModalDraftValues(prev => {
      const draft = prev[paramId];
      if (!draft) return prev;

      const updatedDraft = { ...draft, [field]: newValue };
      
      // Auto-validate as user types inside review modal
      if (field === "value") {
        const valStatus = getValidation(paramId, newValue);
        // Automatically set shouldImport to true if corrected value is now valid
        updatedDraft.shouldImport = newValue.trim() !== "" && valStatus.isValid;
      }

      return {
        ...prev,
        [paramId]: updatedDraft
      };
    });
  };

  // Toggle override to import an out-of-range value anyway
  const handleModalImportToggle = (paramId: string, checked: boolean) => {
    setModalDraftValues(prev => {
      const draft = prev[paramId];
      if (!draft) return prev;
      return {
        ...prev,
        [paramId]: {
          ...draft,
          shouldImport: checked
        }
      };
    });
  };

  // Direct manual mapping creator
  const handleAddCustomMapping = (e: React.FormEvent) => {
    e.preventDefault();
    if (!userHeaderInput.trim()) return;

    const key = userHeaderInput.trim();
    // Prevent duplicates
    const updated = [...customMappings].filter(m => !(m.portalId === selectedPortalId && m.userHeader.toLowerCase() === key.toLowerCase()));
    
    // Filter out previous mappings of this portal field to keep it clean, if preferred
    const cleaned = updated.filter(m => m.portalId !== selectedPortalId);
    cleaned.push({ portalId: selectedPortalId, userHeader: key });

    setCustomMappings(cleaned);
    localStorage.setItem("pulp_quality_custom_mappings", JSON.stringify(cleaned));
    setUserHeaderInput("");

    setNotification({
      type: "success",
      message: `Mapping rule learned: Excel label "${key}" is now linked to "${PARAMETERS.find(p => p.id === selectedPortalId)?.name}"!`
    });
  };

  // Delete a mapping memory rule
  const handleDeleteMapping = (portalId: string, userHeader: string) => {
    const filtered = customMappings.filter(m => !(m.portalId === portalId && m.userHeader === userHeader));
    setCustomMappings(filtered);
    localStorage.setItem("pulp_quality_custom_mappings", JSON.stringify(filtered));
    setNotification({
      type: "info",
      message: "Learned mapping rule deleted."
    });
  };

  // Reset mapping memory completely
  const handleResetMappingMemory = () => {
    if (confirm("Are you sure you want to reset all custom mapping rules learned by the AI?")) {
      setCustomMappings([]);
      localStorage.removeItem("pulp_quality_custom_mappings");
      setNotification({
        type: "success",
        message: "AI mapping memory reset to default standards."
      });
    }
  };

  // Handle manual input in core table
  const handleInputChange = (paramId: string, field: "result" | "remark", value: string) => {
    setFormData(prev => ({
      ...prev,
      [paramId]: {
        ...prev[paramId],
        [field]: value
      }
    }));
  };

  // Load standard Demo Excel format
  const handleLoadDemoData = () => {
    setRawPasteText(DEMO_EXCEL_DATA);
    setActiveTab("import");
    setNotification({
      type: "info",
      message: "Loaded demo quality data. Click 'Analyze & Match with AI' to parse!"
    });
  };

  // Read binary .xlsx, .xls, or plain text .csv files and extract data
  const handleExcelAndCSVUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const fileExtension = file.name.split('.').pop()?.toLowerCase();
    const reader = new FileReader();

    if (fileExtension === "csv" || fileExtension === "txt") {
      reader.onload = (event) => {
        const text = event.target?.result as string;
        if (text) {
          setRawPasteText(text);
          setNotification({
            type: "success",
            message: `Successfully read CSV file "${file.name}"! Click "Analyze & Match with AI" to match parameters.`
          });
        }
      };
      reader.readAsText(file);
    } else if (fileExtension === "xlsx" || fileExtension === "xls") {
      reader.onload = (event) => {
        try {
          const arrayBuffer = event.target?.result as ArrayBuffer;
          const workbook = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          
          // Convert sheet to comma-separated text
          const csvText = XLSX.utils.sheet_to_csv(worksheet);
          if (csvText && csvText.trim()) {
            setRawPasteText(csvText);
            setNotification({
              type: "success",
              message: `Successfully read Excel sheet "${file.name}" (Sheet: "${firstSheetName}"). Click "Analyze & Match with AI" to match parameters.`
            });
          } else {
            throw new Error("Target worksheet was empty.");
          }
        } catch (error: any) {
          console.error("Excel Parsing Failure:", error);
          setNotification({
            type: "error",
            message: `Failed to read Excel file: ${error.message || "Invalid file"}`
          });
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      setNotification({
        type: "error",
        message: "Unsupported format. Please select an Excel (.xlsx, .xls) or CSV file."
      });
    }
    // Clear input value so upload fires again if same file selected
    e.target.value = "";
  };

  // Query server-side Gemini 3.5-flash to map raw text matching custom mappings
  const handleAnalyzeWithAI = async () => {
    if (!rawPasteText || !rawPasteText.trim()) {
      setNotification({
        type: "error",
        message: "Pasted text is empty. Please paste your sheet or upload a file first!"
      });
      return;
    }

    setIsParsing(true);
    setNotification({
      type: "info",
      message: "AI is parsing spreadsheet text & verifying custom mappings..."
    });

    try {
      const response = await fetch("/api/parse-excel", {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({ 
          rawText: rawPasteText,
          customMappings: customMappings // Feeds user overrides dynamically into the LLM context!
        })
      });

      if (!response.ok) {
        let serverError = "Server-side model mapping failed.";
        try {
          const errData = await response.json();
          if (errData && errData.error) {
            serverError = errData.error;
          }
        } catch (_) {}
        throw new Error(serverError);
      }

      const data: AIParsedResponse = await response.json();
      
      if (data.reports && Array.isArray(data.reports) && data.reports.length > 0) {
        setParsedHourlyReports(data.reports);
        localStorage.setItem("pulp_quality_parsed_hourly_reports", JSON.stringify(data.reports));
        
        // Use the first hour report to populate the standard single-hour mapping review modal
        setParsedResult(data.reports[0].parameters);
        
        // Open the mapping validation review modal
        setIsMappingModalOpen(true);
        
        setNotification({
          type: "success",
          message: `Success! Extracted ${data.reports.length} hourly quality reports from the spreadsheet!`
        });
        
        // Auto navigate to portal sync tab to view the timeline
        setActiveTab("autofill");
      } else if (data.parameters && Array.isArray(data.parameters)) {
        // Fallback for single hour
        const singleReport = {
          hour: selectedHour,
          parameters: data.parameters
        };
        setParsedHourlyReports([singleReport]);
        localStorage.setItem("pulp_quality_parsed_hourly_reports", JSON.stringify([singleReport]));
        setParsedResult(data.parameters);
        setIsMappingModalOpen(true);
        setNotification({
          type: "success",
          message: "Parameter analysis finished! Please review the automated validations."
        });
      } else {
        throw new Error("Unexpected parser return schema.");
      }
    } catch (err: any) {
      console.error(err);
      setNotification({
        type: "error",
        message: err.message || "AI parameter mapping failed. Check connection & server configurations."
      });
    } finally {
      setIsParsing(false);
    }
  };

  // Write approved draft values to the core portal entry fields
  const handleApplyImport = () => {
    const updatedForm = { ...formData };
    const missingKeys: string[] = [];
    const newLearnedMappings: LearnedMapping[] = [...customMappings];

    PARAMETERS.forEach(p => {
      const draft = modalDraftValues[p.id];
      
      if (draft && draft.shouldImport) {
        updatedForm[p.id] = {
          result: draft.value,
          remark: draft.remark
        };

        // AUTO-LEARN mappings from successfully aligned custom header rows
        if (draft.originalKey && draft.originalKey.trim() !== "") {
          const matchedStandardLabel = p.name.toLowerCase() === draft.originalKey.toLowerCase();
          if (!matchedStandardLabel) {
            // Only add if not already present
            const alreadyLearned = newLearnedMappings.some(
              m => m.portalId === p.id && m.userHeader.toLowerCase() === draft.originalKey.toLowerCase()
            );
            if (!alreadyLearned) {
              // Clear previous mappings of this parameter to keep memory fresh & adapted
              const cleaned = newLearnedMappings.filter(m => m.portalId !== p.id);
              cleaned.push({ portalId: p.id, userHeader: draft.originalKey.trim() });
              newLearnedMappings.length = 0;
              newLearnedMappings.push(...cleaned);
            }
          }
        }
      } else {
        // Unchecked or excluded fields are kept empty or flagged as missing
        missingKeys.push(p.name);
      }
    });

    setFormData(updatedForm);
    setCustomMappings(newLearnedMappings);
    localStorage.setItem("pulp_quality_custom_mappings", JSON.stringify(newLearnedMappings));
    setIsMappingModalOpen(false);

    // Notify user of missing parameters to ensure completeness
    const importedCount = 17 - missingKeys.length;
    if (missingKeys.length > 0) {
      setNotification({
        type: "info",
        message: `Import complete! Populated ${importedCount} of 17 fields. ${missingKeys.length} fields left empty since they were not in the sheet or failed validation.`
      });
    } else {
      setNotification({
        type: "success",
        message: "Excellent! All 17 pulp parameters successfully mapped, validated, and entered!"
      });
    }
  };

  // Load a single hour report from multi-hour sheet buffers and instantly copy its payload
  const handleLoadAndCopyHourReport = (report: AIParsedHourlyReport) => {
    setSelectedHour(report.hour);
    
    // Update active form values with the parameters in this hourly report
    const updatedForm = { ...formData };
    PARAMETERS.forEach(p => {
      const match = report.parameters.find(r => r.id === p.id);
      updatedForm[p.id] = {
        result: match?.value || "",
        remark: match?.remark || ""
      };
    });
    setFormData(updatedForm);

    // Format the date and time for Parle Agro
    const formattedDateTime = formatToParleAgroDateTime(selectedDate, report.hour);
    
    // Generate the portal payload
    const payload = {
      metadata: {
        processor: portalProcessor,
        dateTime: formattedDateTime,
        packagingType: portalPackagingType,
        materialType: portalMaterialType
      },
      parameters: {} as { [paramId: string]: { name: string; value: string; remark: string } }
    };

    PARAMETERS.forEach(p => {
      const match = report.parameters.find(r => r.id === p.id);
      payload.parameters[p.id] = {
        name: p.name,
        value: match?.value || "",
        remark: match?.remark || ""
      };
    });

    executeCopy(JSON.stringify(payload), `Quality Data Payload (Hour ${report.hour})`, `⚡ Loaded Hour ${report.hour} & copied its Portal Payload to Clipboard! Open Parle Agro tab and run the bookmarklet.`);
  };

  // Clear loaded spreadsheet hour buffers
  const handleClearHourlyCache = () => {
    setParsedHourlyReports([]);
    localStorage.removeItem("pulp_quality_parsed_hourly_reports");
    setNotification({
      type: "info",
      message: "Cleared all hour-by-hour spreadsheet cache buffers."
    });
  };

  // Clear core entry form
  const handleClearForm = () => {
    if (confirm("Reset current parameter values?")) {
      const reset = { ...formData };
      PARAMETERS.forEach(p => {
        reset[p.id] = { result: "", remark: "" };
      });
      setFormData(reset);
      setNotification({
        type: "info",
        message: "Entry portal has been reset."
      });
    }
  };

  // Copy standard text rubric parameters to clipboard for copy-pasting
  const handleCopyRubric = () => {
    const header = "Parameter Name\tResult\tRemark\n";
    const body = PARAMETERS.map(p => `${p.name}\t${p.target}\t[Optional Remark]`).join("\n");
    executeCopy(header + body, "Excel Rubric Schema", "Excel Rubric schema copied to clipboard! Paste it directly in Excel.");
  };

  // Copy 24-Hour (Time-Based) rubric schema to clipboard
  const handleCopy24HourRubric = () => {
    const header = "Hour\tParameter Name\tResult\tRemark\n";
    const rows = [];
    for (let h = 1; h <= 24; h++) {
      const hrStr = String(h).padStart(2, "0") + ":00";
      PARAMETERS.forEach(p => {
        rows.push(`${hrStr}\t${p.name}\t${p.target}\t[Optional Remark]`);
      });
    }
    executeCopy(header + rows.join("\n"), "24-Hour Rubric Schema", "📋 24-Hour Time-Based Rubric copied! Ready to paste into Excel.");
  };

  // Download rubric CSV Template
  const handleDownloadTemplate = () => {
    const blob = new Blob([RUBRIC_TEMPLATE_CSV], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", "pulp_quality_parameter_rubric.csv");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    setNotification({
      type: "success",
      message: "Standard Rubric spreadsheet downloaded. Keep header columns matching for instant automation!"
    });
  };

  // Download 24-Hour (Time-Based) Rubric CSV Template
  const handleDownload24HourTemplate = () => {
    const header = "Hour,Parameter,Result,Remark\n";
    const rows = [];
    for (let h = 1; h <= 24; h++) {
      const hrStr = String(h).padStart(2, "0") + ":00";
      PARAMETERS.forEach(p => {
        // Enclose names/targets/remarks in quotes to handle special characters cleanly
        rows.push(`${hrStr},"${p.name}","${p.target}","[Optional Remark]"`);
      });
    }
    const csvContent = header + rows.join("\n");
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", "pulp_quality_24h_rubric_template.csv");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    setNotification({
      type: "success",
      message: "📥 24-Hour Time-Based Rubric template downloaded! Fill and upload under Excel Sync."
    });
  };

  // Save entry form state to local historical database
  const handleSaveRecord = () => {
    const recordId = `${selectedDate}_${selectedHour.replace(":", "")}`;
    const filledCount = Object.keys(formData).filter(k => formData[k].result.trim() !== "").length;
    
    const newRecord: HourlyRecord = {
      id: recordId,
      date: selectedDate,
      hour: selectedHour,
      parameters: {},
      timestamp: Date.now()
    };

    PARAMETERS.forEach(p => {
      newRecord.parameters[p.id] = {
        result: formData[p.id].result,
        remark: formData[p.id].remark
      };
    });

    const updatedHistory = [...history];
    const existingIdx = updatedHistory.findIndex(h => h.id === recordId);
    if (existingIdx >= 0) {
      updatedHistory[existingIdx] = newRecord;
    } else {
      updatedHistory.unshift(newRecord);
    }

    saveHistoryLogs(updatedHistory);
    setNotification({
      type: "success",
      message: `Saved Hourly Log for ${selectedDate} at ${selectedHour} (${filledCount}/17 parameters recorded).`
    });
  };

  // Load a record from database back to active entry fields
  const handleLoadRecord = (record: HourlyRecord) => {
    setSelectedDate(record.date);
    setSelectedHour(record.hour);

    const loaded: typeof formData = {};
    PARAMETERS.forEach(p => {
      const saved = record.parameters[p.id];
      loaded[p.id] = {
        result: saved?.result || "",
        remark: saved?.remark || ""
      };
    });

    setFormData(loaded);
    setNotification({
      type: "info",
      message: `Active slot loaded: ${record.date} @ ${record.hour}`
    });
  };

  // Delete specific hourly record
  const handleDeleteRecord = (id: string, e: React.MouseEvent) => {
    e.stopPropagation();
    if (confirm("Delete this historical quality record?")) {
      const updated = history.filter(h => h.id !== id);
      saveHistoryLogs(updated);
      setNotification({
        type: "info",
        message: "Historical log record removed."
      });
    }
  };

  // Export full history database as CSV
  const handleExportCSV = () => {
    if (history.length === 0) {
      setNotification({
        type: "error",
        message: "No logs found to export. Please save some hourly records first."
      });
      return;
    }

    let csv = "Date,Hour";
    PARAMETERS.forEach(p => {
      csv += `,${p.name} (Result),${p.name} (Remark)`;
    });
    csv += "\n";

    history.forEach(h => {
      let row = `"${h.date}","${h.hour}"`;
      PARAMETERS.forEach(p => {
        const d = h.parameters[p.id] || { result: "", remark: "" };
        const cleanR = d.result.replace(/"/g, '""');
        const cleanRem = d.remark.replace(/"/g, '""');
        row += `,"${cleanR}","${cleanRem}"`;
      });
      csv += row + "\n";
    });

    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", `pulp_historical_reports_${new Date().toISOString().split('T')[0]}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    setNotification({
      type: "success",
      message: "Historical quality database successfully exported to CSV!"
    });
  };

  // Statistics summaries
  const calculateFormStats = () => {
    let filled = 0;
    let valid = 0;
    let invalid = 0;
    const missingNames: string[] = [];

    PARAMETERS.forEach(p => {
      const field = formData[p.id];
      if (field.result.trim() !== "") {
        filled++;
        const check = getValidation(p.id, field.result);
        if (check.isValid) valid++;
        else invalid++;
      } else {
        missingNames.push(p.name);
      }
    });

    return { filled, valid, invalid, missingNames };
  };

  const { filled: curFilled, valid: curValid, invalid: curInvalid, missingNames: curMissing } = calculateFormStats();

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 pb-16 font-sans">
      
      {/* Toast banner announcements */}
      <AnimatePresence>
        {notification && (
          <motion.div
            initial={{ opacity: 0, y: -20, scale: 0.95 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: -20, scale: 0.95 }}
            className={`fixed top-4 right-4 z-50 p-4 rounded-xl shadow-lg border flex items-center gap-3 max-w-md ${
              notification.type === "success" 
                ? "bg-emerald-50 border-emerald-200 text-emerald-800" 
                : notification.type === "error" 
                ? "bg-rose-50 border-rose-200 text-rose-800" 
                : "bg-blue-50 border-blue-200 text-blue-800"
            }`}
          >
            {notification.type === "success" ? (
              <CheckCircle className="w-5 h-5 text-emerald-600 flex-shrink-0" />
            ) : notification.type === "error" ? (
              <AlertCircle className="w-5 h-5 text-rose-600 flex-shrink-0" />
            ) : (
              <Info className="w-5 h-5 text-blue-600 flex-shrink-0" />
            )}
            <p className="text-xs font-semibold leading-relaxed">{notification.message}</p>
          </motion.div>
        )}
      </AnimatePresence>

      {/* Premium Industrial Masthead */}
      <header className="bg-slate-900 text-white py-6 px-4 md:px-8 border-b-4 border-amber-500 shadow-md">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
          <div>
            <div className="flex items-center gap-2 mb-1.5">
              <span className="px-2 py-0.5 bg-amber-500 rounded text-slate-950 font-bold text-[10px] uppercase tracking-wider">QC Automation</span>
              <h1 className="text-2xl font-extrabold tracking-tight">Pulp Quality Parameter Portal</h1>
            </div>
            <p className="text-slate-400 text-xs">Automated Excel mapping, real-time validations, and adaptive AI translation rules</p>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <button 
              onClick={handleDownloadTemplate}
              className="flex items-center gap-2 px-3.5 py-2 bg-slate-800 hover:bg-slate-700 text-slate-200 rounded-lg text-xs border border-slate-700 transition-colors font-medium cursor-pointer"
            >
              <FileDown className="w-4 h-4 text-amber-500" />
              <span>Standard CSV Rubric</span>
            </button>

            <button 
              onClick={handleExportCSV}
              className="flex items-center gap-2 px-4 py-2 bg-amber-500 hover:bg-amber-600 text-slate-950 rounded-lg text-xs font-bold transition-colors cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>Export Reports Archive</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Grid View */}
      <main className="max-w-7xl mx-auto mt-6 px-4 md:px-8 grid grid-cols-1 lg:grid-cols-12 gap-6">
        
        {/* Left column: AI Operations Sidebar Panel */}
        <section className="lg:col-span-4 flex flex-col gap-6">

          {/* Timeframe Selection Card */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-5">
            <h2 className="text-sm font-bold text-slate-800 flex items-center gap-2 mb-4">
              <Clock className="w-4 h-4 text-indigo-500" />
              <span>Hourly Reporting Shift</span>
            </h2>

            <div className="grid grid-cols-2 gap-3.5">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1">Date</label>
                <div className="relative">
                  <Calendar className="absolute left-2.5 top-2.5 w-3.5 h-3.5 text-slate-400 pointer-events-none" />
                  <input 
                    type="date"
                    value={selectedDate}
                    onChange={(e) => setSelectedDate(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 hover:border-slate-300 rounded-lg py-1.5 pl-8 pr-2 text-xs focus:outline-none focus:ring-2 focus:ring-amber-400 font-semibold"
                  />
                </div>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-1">Shift Hour</label>
                <div className="relative">
                  <Clock className="absolute left-2.5 top-2.5 w-3.5 h-3.5 text-slate-400 pointer-events-none" />
                  <select 
                    value={selectedHour}
                    onChange={(e) => setSelectedHour(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 hover:border-slate-300 rounded-lg py-1.5 pl-8 pr-2 text-xs focus:outline-none focus:ring-2 focus:ring-amber-400 font-semibold"
                  >
                    {Array.from({ length: 24 }).map((_, i) => {
                      const hr = String(i + 1).padStart(2, "0") + ":00";
                      return <option key={hr} value={hr}>{hr}</option>;
                    })}
                  </select>
                </div>
              </div>
            </div>

            <div className="mt-4 pt-3.5 border-t border-slate-100 flex items-center justify-between">
              <span className="text-[11px] text-slate-500">Selected Slot Status:</span>
              {history.some(log => log.date === selectedDate && log.hour === selectedHour) ? (
                <span className="inline-flex items-center px-2 py-0.5 rounded text-[10px] font-bold bg-indigo-50 text-indigo-700 border border-indigo-200">
                  ✏️ Slot Saved (Will Overwrite)
                </span>
              ) : (
                <span className="inline-flex items-center px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-50 text-emerald-700 border border-emerald-200">
                  🆕 Available Slot
                </span>
              )}
            </div>
          </div>

          {/* AI Synchronization & Learning Center Panel */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden flex flex-col">
            
            {/* Sidebar Tabs */}
            <div className="flex bg-slate-100 border-b border-slate-200 text-xs">
              <button
                onClick={() => setActiveTab("import")}
                className={`flex-1 py-2.5 font-bold flex items-center justify-center gap-1.5 border-b-2 transition-colors cursor-pointer ${
                  activeTab === "import" 
                    ? "bg-white border-amber-500 text-slate-900" 
                    : "text-slate-500 hover:text-slate-800 hover:bg-slate-50"
                }`}
              >
                <UploadCloud className="w-3.5 h-3.5 text-indigo-500" />
                <span>Excel Sync</span>
              </button>
              
              <button
                onClick={() => setActiveTab("autofill")}
                className={`flex-1 py-2.5 font-bold flex items-center justify-center gap-1.5 border-b-2 transition-colors cursor-pointer ${
                  activeTab === "autofill" 
                    ? "bg-white border-amber-500 text-slate-900" 
                    : "text-slate-500 hover:text-slate-800 hover:bg-slate-50"
                }`}
              >
                <Sparkles className="w-3.5 h-3.5 text-amber-500 animate-pulse" />
                <span>Portal Sync</span>
              </button>

              <button
                onClick={() => setActiveTab("assistant")}
                className={`flex-1 py-2.5 font-bold flex items-center justify-center gap-1.5 border-b-2 transition-colors cursor-pointer ${
                  activeTab === "assistant" 
                    ? "bg-white border-amber-500 text-slate-900" 
                    : "text-slate-500 hover:text-slate-800 hover:bg-slate-50"
                }`}
              >
                <Brain className="w-3.5 h-3.5 text-indigo-500" />
                <span>AI Memory ({customMappings.length})</span>
              </button>

              <button
                onClick={() => setActiveTab("rubrics")}
                className={`flex-1 py-2.5 font-bold flex items-center justify-center gap-1.5 border-b-2 transition-colors cursor-pointer ${
                  activeTab === "rubrics" 
                    ? "bg-white border-amber-500 text-slate-900" 
                    : "text-slate-500 hover:text-slate-800 hover:bg-slate-50"
                }`}
              >
                <BookOpen className="w-3.5 h-3.5 text-slate-500" />
                <span>Rubrics</span>
              </button>
            </div>

            <div className="p-5 flex-1">
              
              {/* Tab 1: Excel Import paste box */}
              {activeTab === "import" && (
                <div className="space-y-4">
                  <div>
                    <h3 className="text-xs font-bold text-slate-800">Copy & Paste Spreadsheet Rows</h3>
                    <p className="text-[10px] text-slate-500 mt-0.5">Simply highlight columns in Excel, copy, and paste below. Both cell text and file uploads are processed automatically.</p>
                  </div>

                  <textarea
                    value={rawPasteText}
                    onChange={(e) => setRawPasteText(e.target.value)}
                    placeholder="Paste cells here...&#10;Pasteurizing Temp    108.8    Approved&#10;Acidity              0.75     Normal..."
                    rows={8}
                    className="w-full bg-slate-50 border border-slate-200 hover:border-slate-300 rounded-lg p-2.5 text-[11px] font-mono focus:outline-none focus:ring-2 focus:ring-amber-400 focus:bg-white transition-colors"
                  />

                  <div className="flex items-center justify-between gap-2.5 pt-1">
                    <label className="flex items-center gap-1.5 px-3 py-1.5 bg-slate-100 hover:bg-slate-200 border border-slate-200 rounded-lg text-xs font-semibold text-slate-700 transition-colors cursor-pointer">
                      <UploadCloud className="w-3.5 h-3.5 text-indigo-600" />
                      <span>Upload Sheet (.xlsx / .csv)</span>
                      <input 
                        type="file" 
                        accept=".xlsx,.xls,.csv,.txt" 
                        onChange={handleExcelAndCSVUpload} 
                        className="hidden" 
                      />
                    </label>

                    <button 
                      onClick={handleLoadDemoData}
                      className="text-xs text-indigo-600 hover:text-indigo-800 font-bold flex items-center gap-1 cursor-pointer"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      <span>Use Demo</span>
                    </button>
                  </div>

                  <button
                    onClick={handleAnalyzeWithAI}
                    disabled={isParsing || !rawPasteText.trim()}
                    className={`w-full py-2.5 rounded-xl text-xs font-bold flex items-center justify-center gap-2 shadow-xs transition-all ${
                      isParsing 
                        ? "bg-slate-100 text-slate-400 cursor-not-allowed" 
                        : !rawPasteText.trim() 
                        ? "bg-slate-100 text-slate-400 cursor-not-allowed" 
                        : "bg-slate-900 hover:bg-slate-800 text-white cursor-pointer"
                    }`}
                  >
                    {isParsing ? (
                      <>
                        <RefreshCw className="w-3.5 h-3.5 animate-spin text-amber-500" />
                        <span>AI Parsing Excel Alignment...</span>
                      </>
                    ) : (
                      <>
                        <Sparkles className="w-3.5 h-3.5 text-amber-400 animate-pulse" />
                        <span>Analyze & Match with AI</span>
                      </>
                    )}
                  </button>
                </div>
              )}

              {/* Tab 1.5: Parle Agro Autofill Sync */}
              {activeTab === "autofill" && (
                <div className="space-y-4">
                  {/* Iframe detection notice */}
                  {isInIframe && (
                    <div className="bg-rose-50 border-2 border-rose-200 rounded-xl p-4 space-y-2 shadow-xs">
                      <div className="flex gap-2.5 items-start">
                        <span className="text-base">⚠️</span>
                        <div>
                          <h4 className="text-xs font-black text-rose-800 uppercase tracking-wide">Browser Copying Restriction Active</h4>
                          <p className="text-[10px] text-rose-700 mt-0.5 leading-relaxed font-semibold">
                            You are currently using this app inside the AI Studio Preview panel. 
                            Browsers <strong className="underline">strictly block automatic clipboard access</strong> inside frames for security.
                          </p>
                        </div>
                      </div>
                      <div className="flex flex-col sm:flex-row gap-2 pt-1">
                        <a
                          href={window.location.href}
                          target="_blank"
                          rel="noreferrer"
                          className="inline-flex items-center justify-center gap-1.5 px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white font-extrabold text-[10px] rounded-lg shadow-sm transition-colors uppercase tracking-wider"
                        >
                          🚀 Open App in New Tab (Recommended)
                        </a>
                        <span className="text-[9px] text-rose-600/80 italic flex items-center justify-center sm:justify-start font-medium">
                          Or select and copy the text fields manually below using Ctrl+C.
                        </span>
                      </div>
                    </div>
                  )}

                  <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 flex items-start gap-2.5">
                    <Sparkles className="w-5 h-5 text-amber-600 flex-shrink-0" />
                    <div>
                      <h4 className="text-xs font-extrabold text-amber-800">Zero-Touch Autofill Technology</h4>
                      <p className="text-[10px] text-amber-700 mt-0.5 leading-relaxed font-medium">
                        You can populate all 17 parameter rows and header selections inside your external <strong>Parle Agro Portal</strong> instantly in 1 click! No manual copy-pasting required.
                      </p>
                    </div>
                  </div>
                  
                  {/* Bookmarklet & Tampermonkey setup */}
                  <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5 space-y-4">
                    <div>
                      <span className="text-[10px] font-bold text-indigo-700 uppercase tracking-wider block">Step 1: Select Your Integration Method</span>
                      <p className="text-[10px] text-slate-500 font-semibold mt-0.5 leading-relaxed">
                        Choose one of the three options below to set up your autofill automation. 
                        <strong className="text-amber-600 block sm:inline ml-1">Method C is 100% immune to portal blocks!</strong>
                      </p>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-3 gap-3 py-1">
                      {/* Method A: Drag and Drop */}
                      <div className="bg-white p-3.5 border border-slate-200 rounded-xl flex flex-col justify-between items-center text-center space-y-2">
                        <div>
                          <span className="text-[9px] font-black text-slate-400 uppercase tracking-wider block">Method A</span>
                          <span className="text-[10px] font-extrabold text-slate-800">Drag Bookmarklet</span>
                        </div>
                        <a
                          ref={(el) => {
                            if (el) {
                              el.setAttribute("href", BOOKMARKLET_CODE);
                            }
                          }}
                          draggable
                          onClick={(e) => {
                            e.preventDefault();
                            setIsInstallModalOpen(true);
                          }}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-amber-400 hover:bg-amber-500 text-slate-950 font-extrabold text-[10px] rounded-lg shadow-sm border border-amber-300 select-none cursor-grab active:cursor-grabbing transition-transform hover:scale-105 active:scale-95"
                          title="Drag this button to your Bookmarks Bar!"
                        >
                          <Sparkles className="w-3.5 h-3.5 text-slate-950" />
                          <span>QA Autofill</span>
                        </a>
                        <p className="text-[9px] text-slate-400 font-medium leading-normal">
                          Drag this yellow button to your Bookmarks Bar, then click it when on the portal.
                        </p>
                      </div>

                      {/* Method B: Copy Code */}
                      <div className="bg-white p-3.5 border border-slate-200 rounded-xl flex flex-col justify-between items-center text-center space-y-2">
                        <div>
                          <span className="text-[9px] font-black text-slate-400 uppercase tracking-wider block">Method B</span>
                          <span className="text-[10px] font-extrabold text-slate-800">Copy Bookmarklet</span>
                        </div>
                        <button
                          onClick={() => {
                            executeCopy(BOOKMARKLET_CODE, "Bookmarklet Code", "📋 Bookmarklet code copied to clipboard! Ready for installation.").then(() => {
                              setIsInstallModalOpen(true);
                            });
                          }}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 font-extrabold text-[10px] rounded-lg shadow-xs border border-indigo-200 transition-colors cursor-pointer"
                        >
                          <span>Copy JS Code</span>
                        </button>
                        <p className="text-[9px] text-slate-400 font-medium leading-normal">
                          Copy the code, then create a manual browser bookmark with this code as its URL.
                        </p>
                      </div>

                      {/* Method C: Tampermonkey Userscript */}
                      <div className="bg-gradient-to-br from-indigo-50 to-amber-50/50 p-3.5 border-2 border-indigo-200 rounded-xl flex flex-col justify-between items-center text-center space-y-2 relative overflow-hidden">
                        <div className="absolute top-0 right-0 bg-indigo-600 text-white text-[8px] font-black px-1.5 py-0.5 rounded-bl-lg uppercase tracking-wider">
                          Recommended
                        </div>
                        <div>
                          <span className="text-[9px] font-black text-indigo-600 uppercase tracking-wider block">Method C (100% Reliable)</span>
                          <span className="text-[10px] font-extrabold text-slate-800">Tampermonkey Script</span>
                        </div>
                        <button
                          onClick={() => {
                            executeCopy(TAMPERMONKEY_SCRIPT, "Tampermonkey Userscript", "📋 Tampermonkey userscript copied! Open Tampermonkey and paste this code.");
                          }}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white font-extrabold text-[10px] rounded-lg shadow-md border border-indigo-700 transition-all hover:scale-105 cursor-pointer active:scale-95"
                        >
                          <span>Copy Userscript</span>
                        </button>
                        <p className="text-[9px] text-indigo-950 font-bold leading-normal">
                          Adds a permanent <strong className="text-amber-600">⚡ Autofill</strong> button on the portal. Immune to CSP blocks!
                        </p>
                      </div>
                    </div>

                    {/* Expandable Tampermonkey Instructions */}
                    <div className="bg-indigo-50/50 border border-indigo-100 rounded-xl p-3 space-y-2">
                      <p className="font-bold text-indigo-900 flex items-center gap-1.5 text-[10px]">
                        <span>🚀</span>
                        <span>How to install Method C (Tampermonkey) in under 1 minute:</span>
                      </p>
                      <ol className="list-decimal pl-4 space-y-1 mt-0.5 text-[10px] text-slate-600 font-bold leading-relaxed">
                        <li>Install the free <a href="https://chrome.google.com/webstore/detail/tampermonkey/dhdgffkkebhmkfjojejmpbldmpobfkfo" target="_blank" rel="referrer noopener" className="text-indigo-600 underline hover:text-indigo-800">Tampermonkey Extension</a> for your browser (Chrome/Edge/Firefox).</li>
                        <li>Click your Tampermonkey browser icon and click <strong className="text-indigo-600">"Create a new script"</strong>.</li>
                        <li>Delete any placeholder code, <strong>paste the copied script</strong> above, and click <strong className="text-slate-800">File &gt; Save</strong> (or press <kbd className="px-1 bg-white border rounded">Ctrl+S</kbd>).</li>
                        <li>Open your <strong>Parle Agro Portal</strong>! A golden <strong className="text-amber-600">⚡ Autofill Quality Data</strong> button will automatically float in your bottom-right corner!</li>
                      </ol>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <div className="space-y-1">
                        <span className="text-[9px] font-extrabold text-slate-500 uppercase tracking-wider block">Bookmarklet Payload (Method A & B):</span>
                        <textarea
                          readOnly
                          value={BOOKMARKLET_CODE}
                          onClick={(e) => {
                            const target = e.target as HTMLTextAreaElement;
                            target.select();
                            executeCopy(BOOKMARKLET_CODE, "Bookmarklet Code", "📋 Bookmarklet code copied from text box!");
                          }}
                          className="w-full h-16 p-2 bg-slate-100 text-slate-600 border border-slate-200 rounded-lg text-[9px] font-mono focus:outline-none focus:ring-1 focus:ring-amber-500 cursor-text select-all"
                        />
                      </div>
                      <div className="space-y-1">
                        <span className="text-[9px] font-extrabold text-indigo-500 uppercase tracking-wider block">Tampermonkey Script Payload (Method C):</span>
                        <textarea
                          readOnly
                          value={TAMPERMONKEY_SCRIPT}
                          onClick={(e) => {
                            const target = e.target as HTMLTextAreaElement;
                            target.select();
                            executeCopy(TAMPERMONKEY_SCRIPT, "Tampermonkey Userscript", "📋 Tampermonkey userscript copied from text box!");
                          }}
                          className="w-full h-16 p-2 bg-slate-100 text-slate-600 border border-slate-200 rounded-lg text-[9px] font-mono focus:outline-none focus:ring-1 focus:ring-indigo-500 cursor-text select-all"
                        />
                      </div>
                    </div>
                    
                    <div className="flex items-center justify-between mt-1 text-[8px]">
                      <span className="text-slate-400 font-medium italic">
                        Tip: Clicking inside the box will select all code.
                      </span>
                      <button
                        onClick={() => {
                          setIsInstallModalOpen(true);
                        }}
                        className="text-indigo-600 hover:text-indigo-800 font-bold underline cursor-pointer"
                      >
                        View Step-by-Step Instructions
                      </button>
                    </div>
                  </div>

                  {/* Bypassing Parle Agro Portal Blocks Section */}
                  <div className="bg-indigo-50/70 border border-indigo-200 rounded-xl p-3.5 space-y-2">
                    <div className="flex gap-2 items-center">
                      <span className="text-sm">🚀</span>
                      <h4 className="text-xs font-black text-indigo-900 uppercase tracking-wide">Not running on Parle Agro Portal? Use this 100% Reliable Fix</h4>
                    </div>
                    <p className="text-[10px] text-indigo-800 leading-relaxed font-semibold">
                      Some browsers or portals have security rules (called Content Security Policy) that block clicking bookmarklets. 
                    </p>
                    <div className="space-y-2 text-[10px] text-slate-700 font-medium bg-white rounded-lg p-3 border border-indigo-100 shadow-2xs">
                      <p className="font-bold text-slate-900 flex items-center gap-1.5 text-[10px]">
                        <span>🛠️</span>
                        <span>How to run Autofill in 10 seconds via Developer Console:</span>
                      </p>
                      <ol className="list-decimal pl-4 space-y-1.5 mt-1 text-[10px] text-slate-600 font-bold leading-relaxed">
                        <li>Copy the <strong className="text-indigo-600">Bookmarklet Code</strong> using Method B above.</li>
                        <li>Open your <strong>Parle Agro Online Testing (QA) page</strong>.</li>
                        <li>Press <kbd className="px-1 bg-slate-100 border border-slate-300 rounded text-[9px] font-mono shadow-xs">F12</kbd> (or <kbd className="px-1 bg-slate-100 border border-slate-300 rounded text-[9px] font-mono shadow-xs">Ctrl+Shift+I</kbd>) on your keyboard to open the browser developer tool panel.</li>
                        <li>Click on the <strong className="text-indigo-600 font-black">Console</strong> tab at the top of that panel.</li>
                        <li>Paste your copied code into the console prompt, and press <kbd className="px-1 bg-slate-100 border border-slate-300 rounded text-[9px] font-mono shadow-xs font-black">Enter</kbd>!</li>
                      </ol>
                      <div className="bg-emerald-50 text-emerald-800 border border-emerald-200 rounded p-1.5 text-[9px] font-bold mt-1.5 text-center flex items-center justify-center gap-1">
                        <span>✓</span>
                        <span>This bypasses all security restrictions, network blocks, and browser limitations!</span>
                      </div>
                    </div>
                  </div>

                  {/* Extracted 24-Hour Timeline */}
                  <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3 shadow-xs">
                    <div className="flex items-center justify-between">
                      <div>
                        <span className="text-[10px] font-bold text-slate-700 uppercase tracking-wider block">⚡ Extracted 24-Hour Quality Buffers</span>
                        <p className="text-[9px] text-slate-400 font-medium">
                          Click any hour to instantly load its 17 parameters & copy the portal payload!
                        </p>
                      </div>
                      {parsedHourlyReports.length > 0 && (
                        <button
                          onClick={handleClearHourlyCache}
                          className="text-[9px] font-bold text-rose-600 hover:text-rose-800 transition-colors cursor-pointer"
                        >
                          Clear Cached Sheet
                        </button>
                      )}
                    </div>

                    {parsedHourlyReports.length === 0 ? (
                      <div className="bg-slate-50 border border-dashed border-slate-200 rounded-lg p-5 text-center">
                        <FileSpreadsheet className="w-6 h-6 text-slate-300 mx-auto mb-1.5" />
                        <p className="text-[10px] text-slate-400 font-medium leading-normal">
                          No 24-hour spreadsheet is currently loaded in memory.<br />
                          Upload a daily report sheet under the <strong>Excel Sync</strong> tab first!
                        </p>
                      </div>
                    ) : (
                      <div className="space-y-3">
                        <div className="text-[9px] font-bold text-emerald-700 bg-emerald-50 border border-emerald-100 rounded-lg p-2 flex items-center gap-1.5 leading-normal">
                          <Sparkles className="w-3.5 h-3.5 text-emerald-500 animate-pulse flex-shrink-0" />
                          <span>AI successfully mapped and segregated <strong>{parsedHourlyReports.length}</strong> hourly reports from your Excel! Click any hour slot below.</span>
                        </div>

                        <div className="grid grid-cols-2 sm:grid-cols-3 gap-2 max-h-56 overflow-y-auto pr-1">
                          {parsedHourlyReports.map((report) => {
                            const filledCount = report.parameters.filter(p => p.value !== null && p.value.trim() !== "").length;
                            const isSelected = selectedHour === report.hour;
                            return (
                              <button
                                key={report.hour}
                                onClick={() => handleLoadAndCopyHourReport(report)}
                                className={`p-2.5 rounded-lg border text-left transition-all cursor-pointer ${
                                  isSelected
                                    ? "bg-amber-50 border-amber-400 ring-2 ring-amber-100"
                                    : "bg-slate-50 hover:bg-slate-100 border-slate-200"
                                }`}
                              >
                                <div className="flex items-center justify-between">
                                  <span className="text-[11px] font-extrabold font-mono text-slate-800">{report.hour}</span>
                                  {isSelected && <span className="w-1.5 h-1.5 rounded-full bg-amber-500 animate-ping" />}
                                </div>
                                <div className="text-[9px] text-slate-500 mt-1 font-semibold flex items-center justify-between">
                                  <span>{filledCount}/17 filled</span>
                                  <span className={`text-[8px] px-1 py-0.2 border rounded font-extrabold uppercase ${
                                    isSelected 
                                      ? "bg-amber-100 border-amber-300 text-amber-800" 
                                      : "bg-white border-slate-200 text-slate-600"
                                  }`}>
                                    {isSelected ? "Copied" : "Copy"}
                                  </span>
                                </div>
                              </button>
                            );
                          })}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Parle Agro Header Sync Mock */}
                  <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3 shadow-xs">
                    <span className="text-[10px] font-bold text-slate-700 uppercase tracking-wider block">Step 2: Match Portal Header Info</span>
                    
                    <p className="text-[10px] text-slate-500 font-medium leading-relaxed">
                      Configure these values to match what you want to auto-select on the Parle Agro header form!
                    </p>

                    <div className="space-y-2.5">
                      <div>
                        <label className="block text-[9px] font-bold text-slate-400 uppercase mb-1">Processor</label>
                        <select
                          value={portalProcessor}
                          onChange={(e) => setPortalProcessor(e.target.value)}
                          className="w-full bg-slate-50 border border-slate-200 rounded-lg py-1 px-2 text-xs font-semibold focus:outline-none focus:ring-1 focus:ring-amber-400"
                        >
                          <option value="ABC Foods - Line 1">ABC Foods - Line 1</option>
                          <option value="ABC Foods - Line 2">ABC Foods - Line 2</option>
                          <option value="Parle Agro Unit 1">Parle Agro Unit 1</option>
                        </select>
                      </div>

                      <div className="grid grid-cols-2 gap-2">
                        <div>
                          <label className="block text-[9px] font-bold text-slate-400 uppercase mb-1">Packaging Type</label>
                          <select
                            value={portalPackagingType}
                            onChange={(e) => setPortalPackagingType(e.target.value)}
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-1 px-2 text-xs font-semibold focus:outline-none focus:ring-1 focus:ring-amber-400"
                          >
                            <option value="Aseptic Bag">Aseptic Bag</option>
                            <option value="PET Bottle">PET Bottle</option>
                            <option value="Tetra Pak">Tetra Pak</option>
                          </select>
                        </div>

                        <div>
                          <label className="block text-[9px] font-bold text-slate-400 uppercase mb-1">Material Type</label>
                          <select
                            value={portalMaterialType}
                            onChange={(e) => setPortalMaterialType(e.target.value)}
                            className="w-full bg-slate-50 border border-slate-200 rounded-lg py-1 px-2 text-xs font-semibold focus:outline-none focus:ring-1 focus:ring-amber-400"
                          >
                            <option value="TMP 21.7 deg brix">TMP 21.7 deg brix</option>
                            <option value="Alphonso 16 deg brix">Alphonso 16 deg brix</option>
                            <option value="Mango Pulp 15 deg brix">Mango Pulp 15 deg brix</option>
                          </select>
                        </div>
                      </div>

                      <div>
                        <label className="block text-[9px] font-bold text-slate-400 uppercase mb-0.5">Parle Agro Date &amp; Time Format Preview</label>
                        <span className="font-mono text-xs font-extrabold text-indigo-700 bg-indigo-50/50 border border-indigo-100 rounded-lg py-1 px-2.5 block text-center">
                          {formatToParleAgroDateTime(selectedDate, selectedHour)}
                        </span>
                      </div>
                    </div>
                  </div>

                  {/* Copy payload button */}
                  <div className="pt-1">
                    <span className="text-[10px] font-bold text-indigo-700 uppercase tracking-wider block mb-1.5">Step 3: Transfer &amp; Autofill</span>
                    <button
                      onClick={handleCopyAutofillPayload}
                      disabled={curFilled === 0}
                      className={`w-full py-3 rounded-xl text-xs font-bold flex items-center justify-center gap-2 shadow-md transition-all ${
                        curFilled === 0
                          ? "bg-slate-100 text-slate-400 cursor-not-allowed border border-slate-200"
                          : "bg-[#1e40af] hover:bg-blue-800 text-white cursor-pointer hover:scale-[1.02] active:scale-[0.98]"
                      }`}
                    >
                      <Sparkles className="w-4 h-4 text-amber-400 animate-pulse" />
                      <span>Copy Portal Autofill Payload ({curFilled}/17 filled)</span>
                    </button>
                    <p className="text-[9px] text-center text-slate-400 mt-2 font-medium">
                      After copying, go to the Parle Agro "Online Testing" page and click your bookmarklet!
                    </p>

                    {curFilled > 0 && (
                      <div className="space-y-1 mt-3 bg-slate-50 border border-slate-200 rounded-lg p-2.5">
                        <div className="flex items-center justify-between">
                          <span className="text-[9px] font-extrabold text-slate-500 uppercase tracking-wider block">Quality Data Payload Backup:</span>
                          <button
                            onClick={() => {
                              const formattedDateTime = formatToParleAgroDateTime(selectedDate, selectedHour);
                              const payload = {
                                metadata: {
                                  processor: portalProcessor,
                                  dateTime: formattedDateTime,
                                  packagingType: portalPackagingType,
                                  materialType: portalMaterialType
                                },
                                parameters: {} as { [paramId: string]: { name: string; value: string; remark: string } }
                              };
                              PARAMETERS.forEach(p => {
                                payload.parameters[p.id] = {
                                  name: p.name,
                                  value: formData[p.id].result,
                                  remark: formData[p.id].remark
                                };
                              });
                              executeCopy(JSON.stringify(payload), "Quality Data Payload", "📋 Payload copied to clipboard!");
                            }}
                            className="text-[9px] font-bold text-indigo-600 hover:text-indigo-800 transition-colors cursor-pointer"
                          >
                            Copy Text
                          </button>
                        </div>
                        <textarea
                          readOnly
                          value={JSON.stringify({
                            metadata: {
                              processor: portalProcessor,
                              dateTime: formatToParleAgroDateTime(selectedDate, selectedHour),
                              packagingType: portalPackagingType,
                              materialType: portalMaterialType
                            },
                            parameters: Object.fromEntries(
                              PARAMETERS.map(p => [
                                p.id,
                                { name: p.name, value: formData[p.id].result, remark: formData[p.id].remark }
                              ])
                            )
                          })}
                          onClick={(e) => {
                            const target = e.target as HTMLTextAreaElement;
                            target.select();
                            const formattedDateTime = formatToParleAgroDateTime(selectedDate, selectedHour);
                            const payload = {
                              metadata: {
                                processor: portalProcessor,
                                dateTime: formattedDateTime,
                                packagingType: portalPackagingType,
                                materialType: portalMaterialType
                              },
                              parameters: {} as { [paramId: string]: { name: string; value: string; remark: string } }
                            };
                            PARAMETERS.forEach(p => {
                              payload.parameters[p.id] = {
                                name: p.name,
                                value: formData[p.id].result,
                                remark: formData[p.id].remark
                              };
                            });
                            executeCopy(JSON.stringify(payload), "Quality Data Payload", "📋 Payload copied!");
                          }}
                          className="w-full h-16 p-1.5 bg-white text-slate-500 border border-slate-200 rounded-lg text-[9px] font-mono focus:outline-none focus:ring-1 focus:ring-amber-500 cursor-text select-all"
                        />
                        <p className="text-[8px] text-slate-400 font-medium italic">
                          Tip: Clicking inside the box above will automatically select and copy the text.
                        </p>
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* Tab 2: AI Learned Mapping Memory */}
              {activeTab === "assistant" && (
                <div className="space-y-4">
                  <div>
                    <h3 className="text-xs font-bold text-slate-800">Adaptive AI Column Mapping Memory</h3>
                    <p className="text-[10px] text-slate-500 mt-0.5">Teach the system custom column names from your Excel file. The AI retains and adapts to these labels in future imports!</p>
                  </div>

                  {/* Manual Trainer Form */}
                  <form onSubmit={handleAddCustomMapping} className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2.5">
                    <span className="text-[10px] font-bold text-indigo-700 uppercase tracking-wide block">Add Manual Mapping Rule</span>
                    
                    <div className="grid grid-cols-1 gap-2">
                      <div>
                        <label className="block text-[9px] font-bold text-slate-400 uppercase mb-0.5">Standard Portal Parameter</label>
                        <select 
                          value={selectedPortalId}
                          onChange={(e) => setSelectedPortalId(e.target.value)}
                          className="w-full bg-white border border-slate-200 rounded px-1.5 py-1 text-[11px] font-semibold focus:outline-none"
                        >
                          {PARAMETERS.map(p => (
                            <option key={p.id} value={p.id}>{p.name} ({p.unit})</option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <label className="block text-[9px] font-bold text-slate-400 uppercase mb-0.5">Your Excel Label / Column Header</label>
                        <input 
                          type="text" 
                          value={userHeaderInput}
                          onChange={(e) => setUserHeaderInput(e.target.value)}
                          placeholder="e.g., Past Temp Hour"
                          className="w-full bg-white border border-slate-200 rounded px-1.5 py-1 text-[11px] font-semibold focus:outline-none"
                        />
                      </div>
                    </div>

                    <button 
                      type="submit"
                      className="w-full py-1 bg-indigo-600 hover:bg-indigo-700 text-white rounded text-[10px] font-bold transition-colors cursor-pointer"
                    >
                      Teach Mapping Rule
                    </button>
                  </form>

                  {/* Rules Memory List */}
                  <div>
                    <div className="flex justify-between items-center mb-1.5">
                      <span className="text-[10px] font-bold text-slate-500 uppercase">Active Rule Memory ({customMappings.length})</span>
                      {customMappings.length > 0 && (
                        <button 
                          onClick={handleResetMappingMemory}
                          className="text-[9px] text-rose-600 hover:text-rose-800 font-semibold"
                        >
                          Clear All
                        </button>
                      )}
                    </div>

                    {customMappings.length === 0 ? (
                      <div className="text-center py-4 bg-slate-50 border border-dashed border-slate-200 rounded-lg text-[10px] text-slate-400">
                        No custom mapping overrides registered. The system is currently matching columns using default industrial rules.
                      </div>
                    ) : (
                      <div className="space-y-1.5 max-h-40 overflow-y-auto pr-1">
                        {customMappings.map((m, i) => {
                          const paramName = PARAMETERS.find(p => p.id === m.portalId)?.name || m.portalId;
                          return (
                            <div key={i} className="flex items-center justify-between bg-white border border-slate-150 p-1.5 rounded text-[10px] shadow-2xs">
                              <div className="truncate max-w-[85%]">
                                <span className="font-bold text-slate-700 bg-slate-100 px-1 py-0.5 rounded text-[9px] mr-1">"{m.userHeader}"</span>
                                <span className="text-slate-400 font-medium">maps to</span>
                                <span className="font-semibold text-indigo-700 ml-1 truncate">{paramName}</span>
                              </div>
                              <button 
                                onClick={() => handleDeleteMapping(m.portalId, m.userHeader)}
                                className="text-slate-400 hover:text-rose-600 p-0.5 hover:bg-slate-50 rounded"
                              >
                                <Trash2 className="w-3 h-3" />
                              </button>
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* Tab 3: Standard Rubric Instructions */}
              {activeTab === "rubrics" && (
                <div className="space-y-5">
                  <div>
                    <h3 className="text-xs font-bold text-slate-800">Spreadsheet Rubric Blueprints</h3>
                    <p className="text-[10px] text-slate-500 mt-0.5">Choose your preferred spreadsheet format. Fill in your quality data, upload, and watch the AI auto-trace and sync your entries hour-by-hour.</p>
                  </div>

                  {/* Option A: 24-Hour Time-Based (Highly Recommended for Batch Logs) */}
                  <div className="p-3 bg-indigo-50/50 rounded-xl border border-indigo-100 space-y-2.5">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-indigo-900 uppercase tracking-wider">Option 1: 24-Hour Time-Based Rubric</span>
                      <span className="inline-flex items-center px-1.5 py-0.5 rounded text-[8px] font-bold bg-indigo-100 text-indigo-700">★ Batch Sync Enabled</span>
                    </div>
                    <p className="text-[9px] text-indigo-700 leading-normal">
                      Includes an <strong>Hour</strong> column from <code>01:00</code> to <code>24:00</code>. Best for syncing the entire day's hourly readings at once.
                    </p>
                    
                    <div className="grid grid-cols-2 gap-2">
                      <button 
                        onClick={handleCopy24HourRubric}
                        className="py-1.5 px-2 bg-white hover:bg-indigo-50 text-indigo-700 border border-indigo-200 rounded-lg text-[10px] font-bold flex items-center justify-center gap-1 cursor-pointer transition-colors"
                      >
                        <Copy className="w-3 h-3" />
                        <span>Copy 24H Schema</span>
                      </button>

                      <button 
                        onClick={handleDownload24HourTemplate}
                        className="py-1.5 px-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-[10px] font-bold flex items-center justify-center gap-1 cursor-pointer transition-colors"
                      >
                        <Download className="w-3 h-3 text-indigo-100" />
                        <span>Download 24H CSV</span>
                      </button>
                    </div>
                  </div>

                  {/* Option B: Standard Single-Hour (Traditional) */}
                  <div className="p-3 bg-slate-50 rounded-xl border border-slate-200 space-y-2.5">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-700 uppercase tracking-wider">Option 2: Single-Hour Rubric</span>
                      <span className="inline-flex items-center px-1.5 py-0.5 rounded text-[8px] font-bold bg-slate-200 text-slate-700">Single Slot Only</span>
                    </div>
                    <p className="text-[9px] text-slate-600 leading-normal">
                      Contains parameters and target levels. Perfect for importing or reviewing a single active test run.
                    </p>

                    {/* Rubric Table Preview */}
                    <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                      <div className="bg-slate-100 py-1 px-2.5 text-[9px] font-bold text-slate-500 border-b border-slate-200 flex justify-between">
                        <span>Standard Parameter Key</span>
                        <span>Target Value</span>
                      </div>
                      <div className="max-h-24 overflow-y-auto text-[10px] divide-y divide-slate-100">
                        {PARAMETERS.slice(0, 5).map(p => (
                          <div key={p.id} className="py-1 px-2.5 flex justify-between font-mono bg-white hover:bg-slate-50">
                            <span className="text-slate-700 truncate">{p.name}</span>
                            <span className="text-slate-500 font-bold">{p.target} {p.unit !== "-" ? p.unit : ""}</span>
                          </div>
                        ))}
                      </div>
                    </div>

                    <div className="grid grid-cols-2 gap-2">
                      <button 
                        onClick={handleCopyRubric}
                        className="py-1.5 px-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-lg text-[10px] font-bold flex items-center justify-center gap-1 cursor-pointer transition-colors"
                      >
                        <Copy className="w-3 h-3 text-slate-500" />
                        <span>Copy Schema</span>
                      </button>

                      <button 
                        onClick={handleDownloadTemplate}
                        className="py-1.5 px-2 bg-slate-800 hover:bg-slate-900 text-white rounded-lg text-[10px] font-bold flex items-center justify-center gap-1 cursor-pointer transition-colors"
                      >
                        <Download className="w-3 h-3 text-slate-300" />
                        <span>Download CSV</span>
                      </button>
                    </div>
                  </div>
                </div>
              )}

            </div>
          </div>

          {/* Historical Logs List */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-5">
            <h2 className="text-sm font-bold text-slate-800 flex items-center gap-2 mb-3.5">
              <History className="w-4 h-4 text-indigo-500" />
              <span>Shift Records Archive ({history.length})</span>
            </h2>
            
            {history.length === 0 ? (
              <div className="py-6 text-center border border-dashed border-slate-200 rounded-xl bg-slate-50/50">
                <Clock className="w-6 h-6 text-slate-300 mx-auto mb-1.5" />
                <p className="text-[11px] text-slate-400 font-bold">No saved entries for today yet.</p>
                <p className="text-[9px] text-slate-400 mt-0.5">Submit the active table values to save logs.</p>
              </div>
            ) : (
              <div className="space-y-1.5 max-h-44 overflow-y-auto pr-1">
                {history.map((h) => {
                  const filledCount = Object.keys(h.parameters).filter(k => h.parameters[k].result.trim() !== "").length;
                  const isCurrent = h.date === selectedDate && h.hour === selectedHour;

                  return (
                    <div
                      key={h.id}
                      onClick={() => handleLoadRecord(h)}
                      className={`flex items-center justify-between p-2 rounded-lg border text-xs cursor-pointer transition-all ${
                        isCurrent 
                          ? "bg-amber-50/50 border-amber-300 ring-2 ring-amber-100" 
                          : "bg-slate-50 hover:bg-slate-100 border-slate-200"
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <div className="bg-slate-200/80 p-1 rounded font-mono text-[9px] font-bold text-slate-700">
                          {h.hour}
                        </div>
                        <div>
                          <p className="font-bold text-slate-700 text-[11px]">{h.date}</p>
                          <p className="text-[9px] text-slate-400 font-semibold">Entered: {filledCount}/17 parameters</p>
                        </div>
                      </div>

                      <div className="flex items-center gap-1.5">
                        <ChevronRight className="w-3 h-3 text-slate-400" />
                        <button
                          onClick={(e) => handleDeleteRecord(h.id, e)}
                          className="p-1 hover:bg-slate-200 text-slate-400 hover:text-rose-600 rounded transition-colors"
                          title="Delete"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>

        </section>

        {/* Right column: Interactive Portal Entry Grid */}
        <section className="lg:col-span-8 flex flex-col gap-6">

          {/* Missing Parameters Notification Banner */}
          {curMissing.length > 0 && (
            <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 flex items-start gap-3 shadow-2xs">
              <AlertTriangle className="w-5 h-5 text-amber-600 flex-shrink-0 mt-0.5" />
              <div className="flex-1">
                <h3 className="text-xs font-extrabold text-amber-800">
                  {curMissing.length === 17 
                    ? "Reporting Table is currently empty. Use 'AI Excel Data Sync' to automate, or enter manual results below!" 
                    : `⚠️ ${curMissing.length} Pulp Quality Parameters Missing`}
                </h3>
                {curMissing.length < 17 && (
                  <p className="text-[11px] text-amber-700 mt-1 font-semibold leading-relaxed">
                    Please key in remaining results for: <span className="font-bold text-amber-800">{curMissing.slice(0, 4).join(", ")}</span>{curMissing.length > 4 ? ` and ${curMissing.length - 4} more.` : "."}
                  </p>
                )}
              </div>
              <div className="text-[10px] font-bold bg-amber-100 text-amber-800 px-2 py-0.5 rounded-full flex-shrink-0">
                {curFilled}/17 Filled
              </div>
            </div>
          )}

          {/* Core Table Portal Frame */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
            
            {/* Table Header Accent Matching Photo */}
            <div className="bg-[#fbbf24] py-3.5 px-6 border-b-2 border-amber-500 shadow-inner flex justify-between items-center">
              <h2 className="text-slate-900 font-extrabold tracking-wider text-base text-center flex-1 uppercase">
                Parameter Details
              </h2>
              
              <button
                onClick={handleClearForm}
                className="text-xs font-bold text-slate-800 hover:text-slate-950 flex items-center gap-1 bg-white/50 hover:bg-white/95 px-2.5 py-1 rounded transition-colors cursor-pointer"
              >
                <RefreshCw className="w-3 h-3" />
                <span>Reset Fields</span>
              </button>
            </div>

            {/* Parameter Entry Table Grid */}
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse min-w-[700px]">
                <thead>
                  <tr className="bg-[#1e40af] text-white text-[10px] font-bold uppercase tracking-wider">
                    <th className="py-3 px-4 border-r border-blue-800 w-[28%]">Parameter</th>
                    <th className="py-3 px-3 border-r border-blue-800 w-[10%] text-center">Unit</th>
                    <th className="py-3 px-2 border-r border-blue-800 w-[7%] text-center">Min</th>
                    <th className="py-3 px-2 border-r border-blue-800 w-[7%] text-center">Max</th>
                    <th className="py-3 px-3 border-r border-blue-800 w-[12%] text-center">Target</th>
                    <th className="py-3 px-4 border-r border-blue-800 w-[18%]">Result</th>
                    <th className="py-3 px-4 w-[18%]">Remark</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {PARAMETERS.map((p, idx) => {
                    const entry = formData[p.id] || { result: "", remark: "" };
                    const validation = getValidation(p.id, entry.result);
                    const isMissing = validation.isMissing;
                    const isValid = validation.isValid;

                    const isZebra = idx % 2 === 1;
                    const rowBg = isZebra ? "bg-blue-50/10" : "bg-white";

                    return (
                      <tr key={p.id} className={`${rowBg} hover:bg-slate-50/70 transition-colors`}>
                        
                        {/* Parameter Column */}
                        <td className="py-2.5 px-4 font-bold text-slate-800 text-xs border-r border-slate-200">
                          {p.name}
                        </td>
                        
                        {/* Unit Column */}
                        <td className="py-2.5 px-3 text-center text-xs font-semibold text-slate-500 border-r border-slate-200">
                          <span className="bg-slate-100 px-1.5 py-0.5 rounded text-[10px]">
                            {p.unit}
                          </span>
                        </td>

                        {/* Limits Columns */}
                        <td className="py-2.5 px-2 text-center text-xs font-semibold text-slate-500 border-r border-slate-200">
                          {p.min === 0 && p.max === 0 ? "-" : p.min}
                        </td>
                        <td className="py-2.5 px-2 text-center text-xs font-semibold text-slate-500 border-r border-slate-200">
                          {p.min === 0 && p.max === 0 ? "-" : p.max}
                        </td>

                        {/* Target Column */}
                        <td className="py-2.5 px-3 text-center text-xs font-extrabold text-slate-600 border-r border-slate-200">
                          {p.target}
                        </td>

                        {/* Result Input Form */}
                        <td className="py-1.5 px-3 border-r border-slate-200">
                          <div className="flex flex-col gap-1">
                            <div className="relative flex items-center">
                              <input
                                type="text"
                                value={entry.result}
                                onChange={(e) => handleInputChange(p.id, "result", e.target.value)}
                                placeholder="Enter value..."
                                className={`w-full py-1.5 px-2 text-xs rounded border transition-all font-bold ${
                                  isMissing 
                                    ? "bg-slate-50 border-slate-200 focus:border-amber-400 focus:bg-white focus:outline-none" 
                                    : !isValid 
                                    ? "bg-rose-50 border-rose-300 text-rose-800 focus:border-rose-500 focus:outline-none focus:ring-1 focus:ring-rose-200" 
                                    : "bg-emerald-50/40 border-emerald-300 text-emerald-800 focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-200"
                                }`}
                              />
                              
                              <div className="absolute right-2.5">
                                {isMissing ? (
                                  <span className="text-[9px] text-slate-400 font-bold tracking-wider">EMPTY</span>
                                ) : !isValid ? (
                                  <AlertCircle className="w-3.5 h-3.5 text-rose-500" />
                                ) : (
                                  <Check className="w-3.5 h-3.5 text-emerald-600 font-bold" />
                                )}
                              </div>
                            </div>

                            {!isMissing && !isValid && (
                              <span className="text-[9px] text-rose-600 font-bold leading-none">
                                {validation.error}
                              </span>
                            )}
                          </div>
                        </td>

                        {/* Remarks Input Column */}
                        <td className="py-1.5 px-3">
                          <input
                            type="text"
                            value={entry.remark}
                            onChange={(e) => handleInputChange(p.id, "remark", e.target.value)}
                            placeholder="Add remarks..."
                            className="w-full py-1.5 px-2 text-xs bg-slate-50/40 hover:bg-white border border-slate-200 hover:border-slate-300 rounded text-slate-700 focus:outline-none focus:bg-white focus:border-indigo-400 transition-colors"
                          />
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Portal Action Footer */}
            <div className="bg-slate-50 px-6 py-4.5 border-t border-slate-200 flex flex-col sm:flex-row justify-between items-center gap-3">
              <div className="text-xs font-bold text-slate-600">
                Shift Form Summary: <span className="text-slate-800 font-extrabold">{curFilled} of 17 Filled</span>
                {curInvalid > 0 && <span className="text-rose-600 ml-2">({curInvalid} range alerts)</span>}
              </div>

              <div className="flex gap-2 w-full sm:w-auto">
                <button
                  onClick={handleSaveRecord}
                  disabled={curFilled === 0}
                  className={`flex-1 sm:flex-initial flex items-center justify-center gap-2 px-6 py-2.5 text-white rounded-lg text-xs font-bold shadow-sm transition-colors cursor-pointer ${
                    curFilled === 0 
                      ? "bg-slate-300 cursor-not-allowed" 
                      : "bg-[#1e40af] hover:bg-blue-800"
                  }`}
                >
                  <Plus className="w-4 h-4" />
                  <span>Save Record ({selectedHour})</span>
                </button>
              </div>
            </div>
          </div>

        </section>

      </main>

      {/* AI Alignment & Validation Control Modal */}
      <AnimatePresence>
        {isMappingModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/70 backdrop-blur-xs">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-4xl w-full max-h-[92vh] overflow-hidden flex flex-col"
            >
              
              {/* Modal Banner */}
              <div className="bg-slate-900 text-white p-5 flex justify-between items-center border-b border-slate-800">
                <div className="flex items-center gap-2.5">
                  <Brain className="w-5.5 h-5.5 text-amber-500" />
                  <div>
                    <h3 className="text-sm font-extrabold">Review & Automated Validation</h3>
                    <p className="text-[10px] text-slate-400">Values that violate parameters limits are flagged and kept deselected until corrected.</p>
                  </div>
                </div>
                <div className="text-right">
                  <span className="text-[10px] font-bold bg-amber-500 text-slate-950 px-2 py-0.5 rounded">
                    Validation Control Live
                  </span>
                </div>
              </div>

              {/* Alignments List Grid */}
              <div className="p-6 overflow-y-auto space-y-4 flex-1">
                
                {/* Global Validation Banner inside Modal */}
                {(Object.values(modalDraftValues) as any[]).some(d => d.value.trim() !== "" && !getValidation(PARAMETERS.find(p => p.id === d.originalKey)?.id || "", d.value).isValid) && (
                  <div className="bg-rose-50 border border-rose-200 rounded-xl p-3 flex items-start gap-2.5 text-xs text-rose-800">
                    <AlertTriangle className="w-4.5 h-4.5 text-rose-600 mt-0.5 flex-shrink-0" />
                    <div>
                      <span className="font-extrabold">Validation Warnings Detected!</span>
                      <p className="text-[11px] text-rose-700 mt-0.5">Some parameters parsed from your Excel spreadsheet are outside recommended industrial thresholds. We have unchecked them by default to prevent auto-populating faulty statistics.</p>
                    </div>
                  </div>
                )}

                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <table className="w-full text-left text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-50 text-slate-500 font-bold uppercase tracking-wider border-b border-slate-200 text-[9px]">
                        <th className="py-2.5 pl-3 w-[5%] text-center">Import</th>
                        <th className="py-2.5 w-[30%]">Target Portal Field</th>
                        <th className="py-2.5 w-[20%]">Source Sheet Key</th>
                        <th className="py-2.5 w-[15%]">Extracted Result</th>
                        <th className="py-2.5 w-[20%]">Automated Validation Check</th>
                        <th className="py-2.5 pr-3 w-[10%] text-center">Conf.</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-medium">
                      {PARAMETERS.map((p) => {
                        const draft = modalDraftValues[p.id];
                        if (!draft) return null;

                        const valStatus = getValidation(p.id, draft.value);
                        const isMissing = valStatus.isMissing;
                        const isValid = valStatus.isValid;

                        let statusBadge = "bg-slate-100 text-slate-600";
                        let statusText = "No Match Found";

                        if (isMissing) {
                          statusBadge = "bg-rose-50 text-rose-600 border border-rose-100 font-bold";
                          statusText = "Missing ⚠️";
                        } else if (!isValid) {
                          statusBadge = "bg-amber-100 text-amber-800 border border-amber-200 font-bold animate-pulse";
                          statusText = "Blocked (Out of range)";
                        } else {
                          statusBadge = "bg-emerald-50 text-emerald-700 border border-emerald-100";
                          statusText = "Valid & Ready";
                        }

                        let confidenceBadge = "bg-slate-100 text-slate-500";
                        if (draft.matchConfidence === "high") confidenceBadge = "bg-emerald-100 text-emerald-800";
                        else if (draft.matchConfidence === "medium") confidenceBadge = "bg-blue-100 text-blue-800";
                        else if (draft.matchConfidence === "low") confidenceBadge = "bg-amber-100 text-amber-800";

                        return (
                          <tr key={p.id} className={`hover:bg-slate-50/50 transition-colors ${!draft.shouldImport && !isMissing ? "bg-rose-50/10" : ""}`}>
                            
                            {/* Toggle checkbox column */}
                            <td className="py-2.5 text-center">
                              <input 
                                type="checkbox"
                                checked={draft.shouldImport}
                                disabled={isMissing}
                                onChange={(e) => handleModalImportToggle(p.id, e.target.checked)}
                                className="w-3.5 h-3.5 accent-indigo-600 rounded cursor-pointer"
                                title={isMissing ? "No parsed data to import" : "Toggle import populate"}
                              />
                            </td>

                            {/* Standard parameter identifier */}
                            <td className="py-2.5 pl-1.5 font-bold text-slate-800">
                              <div>
                                <p className="text-[11px]">{p.name}</p>
                                <p className="text-[9px] text-slate-400 font-medium font-mono">Limits: [{p.min} - {p.max}] {p.unit}</p>
                              </div>
                            </td>

                            {/* Extracted Excel Row Key */}
                            <td className="py-2.5">
                              <input 
                                type="text"
                                value={draft.originalKey}
                                onChange={(e) => handleModalValueChange(p.id, "originalKey", e.target.value)}
                                className="bg-slate-50 border border-slate-200 rounded px-1.5 py-0.5 text-[10px] w-full focus:outline-none focus:bg-white font-mono"
                                placeholder="excel key"
                              />
                            </td>

                            {/* Extracted Result edit textbox */}
                            <td className="py-2.5 pr-2">
                              <input 
                                type="text"
                                value={draft.value}
                                onChange={(e) => handleModalValueChange(p.id, "value", e.target.value)}
                                className={`font-bold text-[11px] border rounded px-1.5 py-0.5 w-full focus:outline-none focus:bg-white ${
                                  isMissing 
                                    ? "bg-slate-100 border-slate-200 text-slate-400" 
                                    : !isValid 
                                    ? "bg-rose-100 border-rose-300 text-rose-800" 
                                    : "bg-emerald-50 border-emerald-300 text-emerald-800"
                                }`}
                                placeholder="empty"
                              />
                            </td>

                            {/* Validation Rule message */}
                            <td className="py-2.5">
                              <div className="flex flex-col">
                                <span className={`inline-block w-fit px-1.5 py-0.5 rounded text-[9px] font-bold ${statusBadge}`}>
                                  {statusText}
                                </span>
                                {!isMissing && !isValid && (
                                  <span className="text-[8px] text-rose-600 font-extrabold mt-0.5 leading-none">
                                    {valStatus.error}
                                  </span>
                                )}
                              </div>
                            </td>

                            {/* Confidence rating */}
                            <td className="py-2.5 pr-3 text-center">
                              <span className={`inline-block px-1.5 py-0.5 rounded text-[9px] font-bold capitalize ${confidenceBadge}`}>
                                {draft.matchConfidence}
                              </span>
                            </td>

                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

              </div>

              {/* Action buttons footer */}
              <div className="bg-slate-50 p-4 border-t border-slate-200 flex justify-between items-center gap-4">
                <span className="text-[10px] font-bold text-slate-500">
                  Ready: {(Object.values(modalDraftValues) as any[]).filter(d => d.shouldImport).length} parameters selected for import
                </span>

                <div className="flex gap-2.5">
                  <button
                    onClick={() => setIsMappingModalOpen(false)}
                    className="px-4 py-2 hover:bg-slate-200 text-slate-600 hover:text-slate-800 rounded-lg text-xs font-bold cursor-pointer"
                  >
                    Cancel & Adjust Sheet Text
                  </button>
                  <button
                    onClick={handleApplyImport}
                    className="px-5 py-2.5 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-bold shadow flex items-center gap-1.5 cursor-pointer"
                  >
                    <Check className="w-4 h-4 text-emerald-400 font-bold" />
                    <span>Approve & Write validated fields</span>
                  </button>
                </div>
              </div>

            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Bookmarklet Setup Instructions Modal */}
      <AnimatePresence>
        {isInstallModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/70 backdrop-blur-xs">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-lg w-full overflow-hidden flex flex-col"
            >
              {/* Header */}
              <div className="bg-slate-900 text-white p-5 flex justify-between items-center border-b border-slate-800">
                <div className="flex items-center gap-2.5">
                  <Sparkles className="w-5 h-5 text-amber-500" />
                  <div>
                    <h3 className="text-xs font-extrabold uppercase tracking-wider text-slate-400">Autofill Bookmarklet Setup</h3>
                    <h4 className="text-sm font-extrabold text-white mt-0.5">QA Autofill Installation Guide</h4>
                  </div>
                </div>
                <button
                  onClick={() => setIsInstallModalOpen(false)}
                  className="text-slate-400 hover:text-white transition-colors cursor-pointer text-lg font-bold"
                >
                  &times;
                </button>
              </div>

              {/* Body */}
              <div className="p-6 space-y-5 overflow-y-auto max-h-[75vh]">
                
                {/* Copy Status Notification inside Modal */}
                {installCopySuccess ? (
                  <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-3.5 flex items-start gap-3">
                    <div className="w-7 h-7 rounded-full bg-emerald-100 flex items-center justify-center text-emerald-600 flex-shrink-0 font-bold text-sm">
                      ✓
                    </div>
                    <div>
                      <h5 className="text-xs font-extrabold text-emerald-800">Code Successfully Copied!</h5>
                      <p className="text-[10px] text-emerald-700 mt-0.5 leading-relaxed font-medium">
                        The JavaScript bookmarklet code is now in your clipboard. Follow the steps below to finish installation.
                      </p>
                    </div>
                  </div>
                ) : (
                  <div className="bg-amber-50 border border-amber-200 rounded-xl p-3.5 flex items-start gap-3">
                    <div className="w-7 h-7 rounded-full bg-amber-100 flex items-center justify-center text-rose-600 flex-shrink-0 font-bold text-sm">
                      !
                    </div>
                    <div>
                      <h5 className="text-xs font-extrabold text-amber-800">Automatic Copy Blocked</h5>
                      <p className="text-[10px] text-amber-700 mt-0.5 leading-relaxed font-medium">
                        Your browser blocked automatic clipboard access. Please manually select the code in the box below and press <strong>Ctrl+C</strong> or <strong>Cmd+C</strong>.
                      </p>
                    </div>
                  </div>
                )}

                {/* Step-by-Step List */}
                <div className="space-y-3.5">
                  <span className="text-[10px] font-extrabold text-slate-400 uppercase tracking-wider block">Follow these 4 simple steps:</span>
                  
                  <div className="space-y-3 font-medium">
                    <div className="flex gap-3 items-start">
                      <div className="w-5 h-5 rounded-full bg-indigo-100 text-indigo-700 flex items-center justify-center text-[10px] font-extrabold flex-shrink-0 mt-0.5">
                        1
                      </div>
                      <div className="text-[11px] text-slate-700 leading-relaxed">
                        <strong className="text-slate-900 font-extrabold">Create a Dummy Bookmark:</strong> Press <kbd className="px-1.5 py-0.5 bg-slate-100 border border-slate-300 rounded text-[9px] font-mono">Ctrl+D</kbd> (or <kbd className="px-1.5 py-0.5 bg-slate-100 border border-slate-300 rounded text-[9px] font-mono">Cmd+D</kbd>) to bookmark this page, and place it on your browser's <strong className="text-indigo-600 font-semibold">Bookmarks Bar</strong>.
                      </div>
                    </div>

                    <div className="flex gap-3 items-start">
                      <div className="w-5 h-5 rounded-full bg-indigo-100 text-indigo-700 flex items-center justify-center text-[10px] font-extrabold flex-shrink-0 mt-0.5">
                        2
                      </div>
                      <div className="text-[11px] text-slate-700 leading-relaxed">
                        <strong className="text-slate-900 font-extrabold">Edit the Bookmark:</strong> Right-click that new bookmark on your Bookmarks Bar, then select <strong className="text-slate-900 font-semibold">Edit</strong> (or <strong className="text-slate-900 font-semibold">Properties</strong>).
                      </div>
                    </div>

                    <div className="flex gap-3 items-start">
                      <div className="w-5 h-5 rounded-full bg-indigo-100 text-indigo-700 flex items-center justify-center text-[10px] font-extrabold flex-shrink-0 mt-0.5">
                        3
                      </div>
                      <div className="text-[11px] text-slate-700 leading-relaxed">
                        <strong className="text-slate-900 font-extrabold">Rename & Paste Code:</strong> Change the bookmark's name to <strong className="text-amber-600 font-extrabold">QA Autofill</strong>, delete the existing text in the <strong className="text-slate-900 font-semibold">URL / Address</strong> field, and paste the copied code there.
                      </div>
                    </div>

                    <div className="flex gap-3 items-start">
                      <div className="w-5 h-5 rounded-full bg-indigo-100 text-indigo-700 flex items-center justify-center text-[10px] font-extrabold flex-shrink-0 mt-0.5">
                        4
                      </div>
                      <div className="text-[11px] text-slate-700 leading-relaxed">
                        <strong className="text-slate-900 font-extrabold">Run on Parle Agro:</strong> Navigate to your Parle Agro portal page. Click the <strong className="text-amber-600 font-extrabold">QA Autofill</strong> bookmark to populate all Quality statistics instantly!
                      </div>
                    </div>
                  </div>
                </div>

                {/* Bookmarklet Code Area */}
                <div className="space-y-1">
                  <div className="flex justify-between items-center">
                    <span className="text-[9px] font-extrabold text-slate-500 uppercase tracking-wider block">Bookmarklet Code Payload:</span>
                    <button
                      onClick={() => {
                        executeCopy(BOOKMARKLET_CODE, "Bookmarklet Code", "📋 Bookmarklet code copied to clipboard! Ready to install.");
                      }}
                      className="text-[10px] font-bold text-indigo-600 hover:text-indigo-800 transition-colors cursor-pointer"
                    >
                      Copy Again 📋
                    </button>
                  </div>
                  <textarea
                    readOnly
                    value={BOOKMARKLET_CODE}
                    onClick={(e) => {
                      const target = e.target as HTMLTextAreaElement;
                      target.select();
                    }}
                    className="w-full h-24 p-2 bg-slate-50 text-slate-600 border border-slate-200 rounded-lg text-[9px] font-mono focus:outline-none focus:ring-1 focus:ring-amber-500 cursor-text select-all"
                  />
                  <p className="text-[8px] text-slate-400 font-medium italic text-right">
                    Click inside the box to highlight the entire code string.
                  </p>
                </div>

              </div>

              {/* Footer */}
              <div className="bg-slate-50 p-4 border-t border-slate-200 flex justify-end">
                <button
                  onClick={() => setIsInstallModalOpen(false)}
                  className="px-5 py-2.5 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-xs font-bold shadow-md cursor-pointer transition-colors"
                >
                  I've Saved the Bookmarklet!
                </button>
              </div>

            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Fallback Manual Copy Modal Overlay */}
      <AnimatePresence>
        {fallbackCopyText && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/80 backdrop-blur-xs">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-md w-full overflow-hidden flex flex-col"
            >
              {/* Header */}
              <div className="bg-rose-900 text-white p-4 flex justify-between items-center border-b border-rose-800">
                <div className="flex items-center gap-2">
                  <span className="text-lg">📋</span>
                  <div>
                    <h4 className="text-xs font-extrabold uppercase tracking-wider text-rose-300">Browser Copy Blocked</h4>
                    <h5 className="text-sm font-extrabold text-white">Manual Copy Helper for {fallbackCopyTitle}</h5>
                  </div>
                </div>
                <button
                  onClick={() => setFallbackCopyText(null)}
                  className="text-rose-300 hover:text-white transition-colors cursor-pointer text-xl font-bold"
                >
                  &times;
                </button>
              </div>

              {/* Body */}
              <div className="p-5 space-y-4">
                <p className="text-[11px] text-slate-600 leading-relaxed font-semibold">
                  Because this app is running inside the <strong className="text-rose-600">AI Studio Preview Panel</strong>, your browser blocks automatic clipboard access for security.
                </p>

                <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 flex gap-2.5">
                  <span className="text-lg flex-shrink-0">👉</span>
                  <p className="text-[10px] text-amber-800 leading-relaxed font-bold">
                    We have highlighted the text below for you. Please press <kbd className="px-1.5 py-0.5 bg-white border border-amber-300 rounded text-[9px] font-mono shadow-xs font-black">Ctrl+C</kbd> (or <kbd className="px-1.5 py-0.5 bg-white border border-amber-300 rounded text-[9px] font-mono shadow-xs font-black">Cmd+C</kbd> on Mac) to copy it!
                  </p>
                </div>

                <div className="space-y-1">
                  <span className="text-[9px] font-extrabold text-slate-400 uppercase tracking-wider block">Selected Text payload:</span>
                  <textarea
                    readOnly
                    autoFocus
                    value={fallbackCopyText}
                    onFocus={(e) => e.target.select()}
                    onClick={(e) => (e.target as HTMLTextAreaElement).select()}
                    className="w-full h-32 p-2 bg-slate-50 text-slate-700 border-2 border-indigo-300 rounded-xl text-[10px] font-mono focus:outline-none focus:ring-2 focus:ring-indigo-500 cursor-text select-all font-semibold"
                  />
                  <div className="flex justify-between items-center text-[8px] text-slate-400 font-medium italic">
                    <span>Click inside to highlight everything if unselected.</span>
                    <span className="text-indigo-600 font-bold">Autofocused & Selected</span>
                  </div>
                </div>
              </div>

              {/* Footer */}
              <div className="bg-slate-50 p-3 border-t border-slate-100 flex justify-end gap-2">
                <button
                  onClick={() => setFallbackCopyText(null)}
                  className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-bold cursor-pointer transition-transform hover:scale-105"
                >
                  Got It, Copied!
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

    </div>
  );
}
