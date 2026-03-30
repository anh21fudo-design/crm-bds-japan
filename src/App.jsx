import React, { useCallback, useEffect, useMemo, useState } from "react";
import { supabase, isSupabaseConfigured } from "./lib/supabase";
import { motion } from "framer-motion";
import * as XLSX from "xlsx";
import {
  Home,
  Users,
  Search,
  Bell,
  CheckCircle2,
  CalendarDays,
  Link as LinkIcon,
  Plus,
  Trash2,
  Pencil,
  MapPin,
  FileCheck,
  Zap,
  Droplets,
  Flame,
  Phone,
  StickyNote,
  Download,
  Train,
  HandCoins,
  UserRoundPlus,
  Building2,
  ExternalLink,
  X,
} from "lucide-react";

const leadSourceOptions = [
  { value: "facebook", label: "Facebook" },
  { value: "referral", label: "Giới thiệu" },
  { value: "tiktok", label: "TikTok" },
  { value: "partner", label: "Đối tác" },
  { value: "other", label: "Khác" },
];

const statusOptions = [
  { value: "new", label: "Khách mới" },
  { value: "searching", label: "Đang tìm nhà" },
  { value: "applied", label: "Đã nộp hồ sơ" },
  { value: "approved", label: "Đỗ hồ sơ" },
  { value: "contracted", label: "Đã ký hợp đồng" },
  { value: "moved_in", label: "Đã vào nhà" },
];

const visaOptions = [
  { value: "student", label: "Du học" },
  { value: "tokutei", label: "Tokutei Ginou" },
  { value: "engineer", label: "Kỹ sư / Gijinkoku" },
  { value: "family", label: "Visa gia đình" },
  { value: "permanent", label: "Vĩnh trú / định trú" },
  { value: "spouse", label: "Vợ/chồng người Nhật" },
  { value: "other", label: "Khác" },
];

const commuteThemes = {
  direct: { badge: "badge-green", panel: "panel-green", score: "score-green" },
  one_transfer: { badge: "badge-amber", panel: "panel-amber", score: "score-amber" },
  two_transfer: { badge: "badge-red", panel: "panel-red", score: "score-red" },
  unknown: { badge: "badge-gray", panel: "panel-gray", score: "score-gray" },
};

const routePresets = [
  {
    keywords: ["osaki", "大崎"],
    stationLabel: "Osaki / 大崎",
    lines: ["JR Yamanote", "Saikyo Line", "Shonan-Shinjuku", "Rinkai直通"],
    areas: ["Ikebukuro", "Itabashi", "Akabane", "Toda", "Musashi-Kosugi"],
    directKeywords: ["osaki","大崎","gotanda","五反田","shinagawa","品川","meguro","目黒","ebisu","恵比寿","shibuya","渋谷","shinjuku","新宿","ikebukuro","池袋","itabashi","板橋","akabane","赤羽","musashikosugi","武蔵小杉"],
    oneTransferKeywords: ["ueno","上野","akihabara","秋葉原","nakano","中野","kichijoji","吉祥寺","kawasaki","川崎","yokohama","横浜"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","matsudo","松戸","kashiwa","柏","omiya","大宮"],
    note: "Ưu tiên ga đi thẳng hoặc đổi tàu 1 lần là đẹp. Rất hợp tìm nhà dọc Saikyo, Yamanote, Shonan-Shinjuku.",
  },
  {
    keywords: ["shinagawa", "品川"],
    stationLabel: "Shinagawa / 品川",
    lines: ["JR Yamanote", "Keihin-Tohoku", "Tokaido", "Yokosuka"],
    areas: ["Kawasaki", "Yokohama", "Oimachi", "Kamata", "Shinagawa-ku"],
    directKeywords: ["shinagawa","品川","tamachi","田町","hamamatsucho","浜松町","gotanda","五反田","osaki","大崎","oimachi","大井町","kamata","蒲田","kawasaki","川崎","yokohama","横浜","musashikosugi","武蔵小杉"],
    oneTransferKeywords: ["shibuya","渋谷","shinjuku","新宿","ikebukuro","池袋","tokyo","東京","kanda","神田"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","matsudo","松戸","kashiwa","柏"],
    note: "Hợp cho khách làm khu nam Tokyo. Nên ưu tiên line đi thẳng như Keihin-Tohoku, Yamanote hoặc Tokaido/Yokosuka side.",
  },
  {
    keywords: ["shibuya", "渋谷"],
    stationLabel: "Shibuya / 渋谷",
    lines: ["JR Yamanote", "Saikyo", "Den-en-toshi", "Toyoko", "Hanzomon/Fukutoshin"],
    areas: ["Sangenjaya", "Nakameguro", "Musashi-Kosugi", "Itabashi", "Wakoshi"],
    directKeywords: ["shibuya","渋谷","ebisu","恵比寿","meguro","目黒","shinjuku","新宿","ikebukuro","池袋","nakameguro","中目黒","musashikosugi","武蔵小杉","sangenjaya","三軒茶屋","itabashi","板橋","wakoshi","和光市"],
    oneTransferKeywords: ["shinagawa","品川","tokyo","東京","ueno","上野","kawasaki","川崎"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","kashiwa","柏","matsudo","松戸"],
    note: "Shibuya có nhiều line mạnh nên ưu tiên ga có chuyến thẳng Den-en-toshi, Toyoko, Saikyo hoặc Fukutoshin.",
  },
  {
    keywords: ["shinjuku", "新宿"],
    stationLabel: "Shinjuku / 新宿",
    lines: ["JR Yamanote", "Chuo-Sobu", "Saikyo", "Odakyu", "Keio"],
    areas: ["Nakano", "Suginami", "Itabashi", "Kawagoe hướng", "Sagamihara hướng"],
    directKeywords: ["shinjuku","新宿","shibuya","渋谷","ikebukuro","池袋","nakano","中野","koenji","高円寺","ogikubo","荻窪","kichijoji","吉祥寺","itabashi","板橋","akabane","赤羽"],
    oneTransferKeywords: ["shinagawa","品川","ueno","上野","kawasaki","川崎","musashikosugi","武蔵小杉","tachikawa","立川"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","matsudo","松戸","kashiwa","柏"],
    note: "Rất hợp cho khách tìm nhà ở dọc Chuo-Sobu hoặc Saikyo vì nhiều chuyến thẳng, ít phải đổi tàu.",
  },
  {
    keywords: ["ikebukuro", "池袋"],
    stationLabel: "Ikebukuro / 池袋",
    lines: ["JR Yamanote", "Saikyo", "Seibu Ikebukuro", "Tobu Tojo", "Marunouchi"],
    areas: ["Nerima", "Itabashi", "Wakoshi", "Asaka", "Tokorozawa hướng"],
    directKeywords: ["ikebukuro","池袋","itabashi","板橋","akabane","赤羽","wakoshi","和光市","asaka","朝霞","narimasu","成増","nerima","練馬","tokorozawa","所沢","shinjuku","新宿","shibuya","渋谷"],
    oneTransferKeywords: ["ueno","上野","akihabara","秋葉原","shinagawa","品川","kawasaki","川崎"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","matsudo","松戸","kashiwa","柏"],
    note: "Khách làm ở Ikebukuro thường rất dễ tối ưu tiền nhà nếu tìm dọc Tobu Tojo, Seibu hoặc Saikyo.",
  },
  {
    keywords: ["tokyo", "東京"],
    stationLabel: "Tokyo / 東京",
    lines: ["JR Yamanote", "Chuo Line", "Keiyo Line", "Marunouchi Line"],
    areas: ["Funabashi", "Nishi-Funabashi", "Koiwa", "Kinshicho", "Ogikubo"],
    directKeywords: ["tokyo","東京","kanda","神田","akihabara","秋葉原","kinshicho","錦糸町","koiwa","小岩","funabashi","船橋","nishifunabashi","西船橋","shinagawa","品川","tamachi","田町","hamamatsucho","浜松町","ogikubo","荻窪"],
    oneTransferKeywords: ["tsudanuma","津田沼","matsudo","松戸","ueno","上野","shinjuku","新宿","ikebukuro","池袋"],
    twoTransferKeywords: ["chiba","千葉","kashiwa","柏","omiya","大宮"],
    note: "Nếu làm ở Tokyo Station, nên ưu tiên ga có line đi thẳng và hạn chế đổi line giờ cao điểm.",
  },
  {
    keywords: ["akihabara", "秋葉原"],
    stationLabel: "Akihabara / 秋葉原",
    lines: ["JR Yamanote", "Keihin-Tohoku", "Chuo-Sobu", "TX"],
    areas: ["Minami-Senju", "Asakusabashi", "Koiwa", "Kita-Senju", "Misato hướng"],
    directKeywords: ["akihabara","秋葉原","kanda","神田","ueno","上野","kinshicho","錦糸町","koiwa","小岩","asakusabashi","浅草橋","kitasenju","北千住","minamisenju","南千住","misato","三郷"],
    oneTransferKeywords: ["funabashi","船橋","nishifunabashi","西船橋","matsudo","松戸","kashiwa","柏","shinjuku","新宿"],
    twoTransferKeywords: ["chiba","千葉","yokohama","横浜","kawasaki","川崎","omiya","大宮"],
    note: "Nên ưu tiên line vào thẳng như Sobu, TX hoặc Keihin-Tohoku để hạn chế đổi line đông người.",
  },
  {
    keywords: ["ueno", "上野"],
    stationLabel: "Ueno / 上野",
    lines: ["JR Yamanote", "Keihin-Tohoku", "Joban Line", "Tokyo Metro Ginza/Hibiya"],
    areas: ["Kita-Senju", "Matsudo", "Kameari", "Nippori", "Minami-Senju"],
    directKeywords: ["ueno","上野","nippori","日暮里","tabata","田端","kitasenju","北千住","matsudo","松戸","kameari","亀有","minamisenju","南千住","asakusa","浅草"],
    oneTransferKeywords: ["kashiwa","柏","akihabara","秋葉原","tokyo","東京","omiya","大宮","kinshicho","錦糸町"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","yokohama","横浜"],
    note: "Khách đi làm ở Ueno thường dễ tìm nhà dọc Joban hoặc Keihin-Tohoku với giá mềm hơn trung tâm.",
  },
  {
    keywords: ["nishifunabashi", "西船橋", "nishi-funabashi"],
    stationLabel: "Nishi-Funabashi / 西船橋",
    lines: ["JR Sobu", "Tozai Line", "Musashino", "Keiyo kết nối"],
    areas: ["Funabashi", "Ichikawa", "Urayasu", "Gyotoku", "Tsudanuma"],
    directKeywords: ["nishifunabashi","西船橋","funabashi","船橋","ichikawa","市川","urayasu","浦安","gyotoku","行徳","tsudanuma","津田沼","koiwa","小岩"],
    oneTransferKeywords: ["kinshicho","錦糸町","tokyo","東京","akihabara","秋葉原","chiba","千葉"],
    twoTransferKeywords: ["matsudo","松戸","kashiwa","柏","shinjuku","新宿","ikebukuro","池袋"],
    note: "Nishi-Funabashi rất tiện để cân bằng giữa giá nhà rẻ hơn và thời gian đi làm hợp lý.",
  },
  {
    keywords: ["tsudanuma", "津田沼"],
    stationLabel: "Tsudanuma / 津田沼",
    lines: ["JR Sobu Rapid", "Sobu Local", "Shin-Keisei"],
    areas: ["Narashino", "Funabashi", "Chiba hướng", "Yatsu", "Okubo"],
    directKeywords: ["tsudanuma","津田沼","funabashi","船橋","narashino","習志野","okubo","大久保","yatsu","谷津","chiba","千葉"],
    oneTransferKeywords: ["nishifunabashi","西船橋","ichikawa","市川","kinshicho","錦糸町","tokyo","東京"],
    twoTransferKeywords: ["matsudo","松戸","kashiwa","柏","shinjuku","新宿","ikebukuro","池袋"],
    note: "Khách làm ở Tsudanuma hoặc lên Tokyo bằng Sobu Rapid thường dễ tìm nhà đầu vào thấp ở Chiba side.",
  },
  {
    keywords: ["matsudo", "松戸"],
    stationLabel: "Matsudo / 松戸",
    lines: ["JR Joban", "Shin-Keisei"],
    areas: ["Kashiwa", "Matsudo", "Kanamachi", "Kita-Kogane", "Shin-Matsudo"],
    directKeywords: ["matsudo","松戸","kashiwa","柏","kanamachi","金町","kitakogane","北小金","shinmatsudo","新松戸","kameari","亀有","kitasenju","北千住"],
    oneTransferKeywords: ["ueno","上野","nippori","日暮里","akihabara","秋葉原","omiya","大宮"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","shinjuku","新宿"],
    note: "Nếu khách làm quanh Matsudo thì nên ưu tiên dọc Joban để tiết kiệm tiền nhà và đi lại đơn giản.",
  },
  {
    keywords: ["kashiwa", "柏"],
    stationLabel: "Kashiwa / 柏",
    lines: ["JR Joban", "Tobu Urban Park"],
    areas: ["Matsudo", "Abiko", "Nagareyama hướng", "Shin-Matsudo", "Minami-Kashiwa"],
    directKeywords: ["kashiwa","柏","abiko","我孫子","minamikashiwa","南柏","matsudo","松戸","shinmatsudo","新松戸","nagareyama","流山"],
    oneTransferKeywords: ["kitasenju","北千住","ueno","上野","akihabara","秋葉原","omiya","大宮"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","shinjuku","新宿"],
    note: "Kashiwa hợp cho khách làm khu Joban north. Nên tránh tư vấn nhà quá lệch sang west Tokyo nếu không cần.",
  },
  {
    keywords: ["omiya", "大宮"],
    stationLabel: "Omiya / 大宮",
    lines: ["Keihin-Tohoku", "Saikyo", "Utsunomiya", "Takasaki", "Shonan-Shinjuku"],
    areas: ["Akabane", "Urawa", "Saitama-shi", "Toda", "Kawaguchi"],
    directKeywords: ["omiya","大宮","urawa","浦和","akabane","赤羽","toda","戸田","kawaguchi","川口","saitama","さいたま","itabashi","板橋"],
    oneTransferKeywords: ["ikebukuro","池袋","shinjuku","新宿","ueno","上野","tokyo","東京"],
    twoTransferKeywords: ["funabashi","船橋","tsudanuma","津田沼","chiba","千葉","yokohama","横浜"],
    note: "Omiya rất hợp với khách ở Saitama side. Nếu dẫn khách sang Chiba side thường commute sẽ xấu hơn rõ rệt.",
  },
  {
    keywords: ["yokohama", "横浜"],
    stationLabel: "Yokohama / 横浜",
    lines: ["JR Keihin-Tohoku", "Tokaido", "Yokosuka", "Toyoko", "Keikyu"],
    areas: ["Kawasaki", "Tsurumi", "Ofuna hướng", "Musashi-Kosugi", "Yokohama-shi"],
    directKeywords: ["yokohama","横浜","kawasaki","川崎","tsurumi","鶴見","musashikosugi","武蔵小杉","ofuna","大船","higashikanagawa","東神奈川"],
    oneTransferKeywords: ["shinagawa","品川","shibuya","渋谷","meguro","目黒","shinjuku","新宿"],
    twoTransferKeywords: ["funabashi","船橋","chiba","千葉","matsudo","松戸","kashiwa","柏","omiya","大宮"],
    note: "Yokohama hợp nhất với khách ở Kanagawa side hoặc south-west Tokyo. East Tokyo/Chiba side thường commute dài hơn.",
  },
];

const defaultForm = {
  id: "",
  name: "",
  snsLink: "",
  phone: "",
  nationality: "",
  visaType: "other",
  employerCompany: "",
  leadSource: "facebook",
  referralDetail: "",
  partnerName: "",
  desiredArea: "",
  desiredStation: "",
  workStation: "",
  budget: "",
  desiredMoveInDate: "",
  preferredContact: "Facebook / LINE / Zalo",
  status: "new",
  applicationDate: "",
  approvalDate: "",
  contractDate: "",
  actualMoveInDate: "",
  commissionAmount: "",
  companyRevenue: "",
  commissionPaidDate: "",
  notes: "",
  calendarLinked: false,
  utilities: { electricity: false, water: false, gas: false },
};

function safeText(value) {
  return String(value || "")
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[\s\-_\/]+/g, "")
    .trim();
}
function keywordMatched(texts, keywords = []) {
  return keywords.some((keyword) => texts.some((text) => safeText(text).includes(safeText(keyword))));
}
function formatDate(dateStr) {
  if (!dateStr) return "-";
  const d = new Date(dateStr);
  if (Number.isNaN(d.getTime())) return dateStr;
  return d.toLocaleDateString("vi-VN");
}
function diffInDays(dateStr) {
  if (!dateStr) return null;
  const today = new Date();
  const target = new Date(dateStr);
  today.setHours(0, 0, 0, 0);
  target.setHours(0, 0, 0, 0);
  return Math.round((target.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
}
function getStatusLabel(status) {
  return statusOptions.find((s) => s.value === status)?.label || status;
}
function getLeadSourceLabel(value) {
  return leadSourceOptions.find((s) => s.value === value)?.label || value || "-";
}
function getVisaLabel(value) {
  return visaOptions.find((s) => s.value === value)?.label || value || "-";
}
function parseMoney(value) {
  if (value === null || value === undefined || value === "") return 0;
  const cleaned = String(value).replace(/[^\d.-]/g, "");
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}
function formatYen(value) {
  return `¥${parseMoney(value).toLocaleString("ja-JP")}`;
}
function formatDateForGoogle(dateStr, hour = 9) {
  if (!dateStr) return "";
  const date = new Date(`${dateStr}T00:00:00`);
  if (Number.isNaN(date.getTime())) return "";
  const start = new Date(date);
  start.setHours(hour, 0, 0, 0);
  const end = new Date(start);
  end.setHours(hour + 1, 0, 0, 0);
  const toGoogle = (d) => {
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const dd = String(d.getDate()).padStart(2, "0");
    const hh = String(d.getHours()).padStart(2, "0");
    const mi = String(d.getMinutes()).padStart(2, "0");
    const ss = String(d.getSeconds()).padStart(2, "0");
    return `${yyyy}${mm}${dd}T${hh}${mi}${ss}`;
  };
  return `${toGoogle(start)}/${toGoogle(end)}`;
}
function buildGoogleCalendarUrl({ title, details, dateStr, hour = 9 }) {
  const dates = formatDateForGoogle(dateStr, hour);
  const params = new URLSearchParams({ action: "TEMPLATE", text: title, details, dates });
  return `https://calendar.google.com/calendar/render?${params.toString()}`;
}
function getRouteSuggestion(workStation) {
  const station = safeText(workStation);
  if (!station) return null;
  const matched = routePresets.find((preset) => preset.keywords.some((keyword) => station.includes(safeText(keyword))));
  if (matched) return matched;
  return {
    stationLabel: workStation,
    lines: ["Ưu tiên line đi thẳng", "Hoặc chỉ đổi tàu 1 lần", "Ưu tiên ga lớn dễ đổi line"],
    areas: ["Tìm nhà gần ga có chuyến nhanh", "Ưu tiên khu đầu line/giữa line", "Tránh tuyến phải đổi 2 lần"],
    directKeywords: [],
    oneTransferKeywords: [],
    twoTransferKeywords: [],
    note: "Chưa có preset riêng cho ga này. Bạn vẫn có thể dùng ga đi làm để tìm nhà dọc line đi thẳng hoặc chỉ đổi 1 lần.",
  };
}
function getCommuteAssessment({ workStation, desiredStation, desiredArea }) {
  const route = getRouteSuggestion(workStation);
  if (!route) return null;
  const compareTexts = [desiredStation, desiredArea].filter(Boolean);
  const workText = safeText(workStation);
  if (!compareTexts.length) {
    return { level: "unknown", label: "Chưa đủ dữ liệu", score: null, note: "Nhập thêm ga muốn tìm hoặc khu vực muốn tìm để app chấm mức thuận tiện đi làm." };
  }
  if (safeText(desiredStation) && workText && safeText(desiredStation).includes(workText)) {
    return { level: "direct", label: "1 line / đi thẳng", score: 98, note: "Ga muốn tìm trùng hoặc rất sát ga đi làm. Đây là mức thuận tiện rất cao." };
  }
  if (keywordMatched(compareTexts, route.directKeywords)) {
    return { level: "direct", label: "1 line / đi thẳng", score: 92, note: "Theo preset Kanto, khu này thường có line đi thẳng hoặc gần như không phải đổi tàu." };
  }
  if (keywordMatched(compareTexts, route.oneTransferKeywords)) {
    return { level: "one_transfer", label: "1 lần chuyển", score: 76, note: "Đi làm vẫn khá ổn, nhưng nên chọn điểm chuyển tàu ít đi bộ và dễ lên line chính." };
  }
  return { level: "two_transfer", label: "2 lần chuyển trở lên", score: 54, note: "Khu này có khả năng phải đổi tàu nhiều hơn. Nên cân nhắc lại nếu khách ưu tiên commute đẹp." };
}
function getCommuteTheme(level) {
  return commuteThemes[level] || commuteThemes.unknown;
}
function reminderItems(client) {
  const moveIn = client.actualMoveInDate;
  if (!moveIn) return [];
  const days = diffInDays(moveIn);
  const items = [];
  if (days !== null && days <= 7 && !client.utilities.electricity) items.push({ type: "electricity", label: "Mở điện", icon: Zap, hour: 9 });
  if (days !== null && days <= 7 && !client.utilities.water) items.push({ type: "water", label: "Mở nước", icon: Droplets, hour: 10 });
  if (days !== null && days <= 7 && !client.utilities.gas) items.push({ type: "gas", label: "Mở gas", icon: Flame, hour: 11 });
  return items;
}

function BadgePill({ children, className = "" }) {
  return <span className={`badge ${className}`}>{children}</span>;
}
function StatCard({ title, value, icon: Icon, hint }) {
  return (
    <div className="card">
      <div className="stat-row">
        <div>
          <div className="muted">{title}</div>
          <div className="stat-value">{value}</div>
          <div className="small-muted">{hint}</div>
        </div>
        <div className="icon-box"><Icon size={20} /></div>
      </div>
    </div>
  );
}
function CommuteScorePanel({ assessment }) {
  if (!assessment) return null;
  const theme = getCommuteTheme(assessment.level);
  return (
    <div className={`score-panel ${theme.panel}`}>
      <div className="score-top">
        <BadgePill className={theme.badge}>{assessment.label}</BadgePill>
        <span className={`score-text ${theme.score}`}>{assessment.score !== null ? `${assessment.score}/100` : "Chưa chấm điểm"}</span>
      </div>
      <div className="small-muted" style={{marginTop: 8}}>{assessment.note}</div>
    </div>
  );
}
function Modal({ open, onClose, title, children }) {
  if (!open) return null;
  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal-card" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head">
          <h3>{title}</h3>
          <button className="icon-button" onClick={onClose}><X size={18} /></button>
        </div>
        {children}
      </div>
    </div>
  );
}
function SelectField({ label, value, onChange, options, placeholder }) {
  return (
    <div>
      <label className="field-label">{label}</label>
      <select className="input" value={value} onChange={(e) => onChange(e.target.value)}>
        {placeholder ? <option value="">{placeholder}</option> : null}
        {options.map((option) => (
          <option key={option.value} value={option.value}>{option.label}</option>
        ))}
      </select>
    </div>
  );
}
function TextField({ label, value, onChange, placeholder = "", type = "text", required = false }) {
  return (
    <div>
      <label className="field-label">{label}</label>
      <input className="input" type={type} value={value} required={required} placeholder={placeholder} onChange={(e) => onChange(e.target.value)} />
    </div>
  );
}
function Info({ icon: Icon, label, value }) {
  return (
    <div className="info-item">
      <Icon size={16} />
      <div>
        <div className="info-label">{label}</div>
        <div className="info-value">{value}</div>
      </div>
    </div>
  );
}
function MiniCard({ label, value }) {
  return (
    <div className="mini-card">
      <div className="small-muted">{label}</div>
      <div className="mini-value">{value}</div>
    </div>
  );
}

function normalizeClient(row) {
  return {
    id: row.id,
    name: row.name || "",
    snsLink: row.sns_link || "",
    phone: row.phone || "",
    nationality: row.nationality || "",
    visaType: row.visa_type || "other",
    employerCompany: row.employer_company || "",
    leadSource: row.lead_source || "facebook",
    referralDetail: row.referral_detail || "",
    partnerName: row.partner_name || "",
    desiredArea: row.desired_area || "",
    desiredStation: row.desired_station || "",
    workStation: row.work_station || "",
    budget: row.budget || "",
    desiredMoveInDate: row.desired_move_in_date || "",
    preferredContact: row.preferred_contact || "Facebook / LINE / Zalo",
    status: row.status || "new",
    applicationDate: row.application_date || "",
    approvalDate: row.approval_date || "",
    contractDate: row.contract_date || "",
    actualMoveInDate: row.actual_move_in_date || "",
    commissionAmount: row.commission_amount != null ? String(row.commission_amount) : "",
    companyRevenue: row.company_revenue != null ? String(row.company_revenue) : "",
    commissionPaidDate: row.commission_paid_date || "",
    notes: row.notes || "",
    calendarLinked: !!row.calendar_linked,
    utilities: {
      ...defaultForm.utilities,
      ...(row.utilities || {}),
    },
  };
}

function toDbClientPayload(form, userId) {
  return {
    user_id: userId,
    name: form.name?.trim() || null,
    sns_link: form.snsLink?.trim() || null,
    phone: form.phone?.trim() || null,
    nationality: form.nationality?.trim() || null,
    visa_type: form.visaType || "other",
    employer_company: form.employerCompany?.trim() || null,
    lead_source: form.leadSource || "facebook",
    referral_detail: form.referralDetail?.trim() || null,
    partner_name: form.partnerName?.trim() || null,
    desired_area: form.desiredArea?.trim() || null,
    desired_station: form.desiredStation?.trim() || null,
    work_station: form.workStation?.trim() || null,
    budget: form.budget?.trim() || null,
    desired_move_in_date: form.desiredMoveInDate || null,
    preferred_contact: form.preferredContact?.trim() || null,
    status: form.status || "new",
    application_date: form.applicationDate || null,
    approval_date: form.approvalDate || null,
    contract_date: form.contractDate || null,
    actual_move_in_date: form.actualMoveInDate || null,
    commission_amount: form.commissionAmount === "" ? null : parseMoney(form.commissionAmount),
    company_revenue: form.companyRevenue === "" ? null : parseMoney(form.companyRevenue),
    commission_paid_date: form.commissionPaidDate || null,
    notes: form.notes?.trim() || null,
    calendar_linked: !!form.calendarLinked,
    utilities: {
      ...defaultForm.utilities,
      ...(form.utilities || {}),
    },
  };
}

export default function App() {
  const [clients, setClients] = useState([]);
  const [form, setForm] = useState(defaultForm);
  const [search, setSearch] = useState("");
  const [filterStatus, setFilterStatus] = useState("all");
  const [filterLeadSource, setFilterLeadSource] = useState("all");
  const [filterVisa, setFilterVisa] = useState("all");
  const [activeTab, setActiveTab] = useState("clients");
  const [editingId, setEditingId] = useState(null);
  const [dialogOpen, setDialogOpen] = useState(false);
  const [session, setSession] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [dataLoading, setDataLoading] = useState(false);
  const [saving, setSaving] = useState(false);
  const [authEmail, setAuthEmail] = useState("");
  const [authMessage, setAuthMessage] = useState("");
  const [appError, setAppError] = useState("");

  const loadClients = useCallback(async () => {
    if (!isSupabaseConfigured || !supabase) return;
    setDataLoading(true);
    setAppError("");
    const { data, error } = await supabase
      .from("clients")
      .select("*")
      .order("created_at", { ascending: false });

    if (error) {
      console.error(error);
      setAppError("Không tải được dữ liệu từ Supabase. Hãy kiểm tra bảng clients và RLS policy.");
      setClients([]);
    } else {
      setClients((data || []).map(normalizeClient));
    }
    setDataLoading(false);
  }, []);

  useEffect(() => {
    if (!isSupabaseConfigured || !supabase) {
      setAuthLoading(false);
      return;
    }

    let mounted = true;
    supabase.auth.getSession().then(({ data, error }) => {
      if (!mounted) return;
      if (error) {
        console.error(error);
        setAppError("Không đọc được phiên đăng nhập Supabase.");
      }
      setSession(data.session ?? null);
      setAuthLoading(false);
      if (data.session) loadClients();
    });

    const { data: authListener } = supabase.auth.onAuthStateChange((_event, nextSession) => {
      setSession(nextSession ?? null);
      setAuthLoading(false);
      if (nextSession) {
        loadClients();
        setAuthMessage("");
      } else {
        setClients([]);
      }
    });

    return () => {
      mounted = false;
      authListener.subscription.unsubscribe();
    };
  }, [loadClients]);

  useEffect(() => {
    if (!session) return;
    if (!("Notification" in window)) return;
    const dueReminders = clients.flatMap((client) => {
      const items = reminderItems(client);
      const days = diffInDays(client.actualMoveInDate);
      return items.map((item) => ({ ...item, client, days }));
    });
    if (Notification.permission === "granted" && dueReminders.length > 0) {
      const first = dueReminders[0];
      new Notification(`Nhắc việc: ${first.label}`, { body: `${first.client.name} sắp vào nhà (${formatDate(first.client.actualMoveInDate)})` });
    }
  }, [clients, session]);

  const stats = useMemo(() => {
    const approved = clients.filter((c) => ["approved", "contracted", "moved_in"].includes(c.status)).length;
    const movingSoon = clients.filter((c) => {
      const d = diffInDays(c.actualMoveInDate);
      return d !== null && d >= 0 && d <= 7;
    }).length;
    const needUtilityAction = clients.filter((c) => reminderItems(c).length > 0).length;
    const totalCommission = clients.reduce((sum, c) => sum + parseMoney(c.commissionAmount), 0);
    const visaTracked = clients.filter((c) => c.visaType && c.visaType !== "other").length;
    const directFriendly = clients.filter((c) => getCommuteAssessment({ workStation: c.workStation, desiredStation: c.desiredStation, desiredArea: c.desiredArea })?.level === "direct").length;
    return { total: clients.length, approved, movingSoon, needUtilityAction, totalCommission, visaTracked, directFriendly };
  }, [clients]);

  const reminders = useMemo(() => {
    return clients
      .flatMap((client) => {
        const days = diffInDays(client.actualMoveInDate);
        return reminderItems(client).map((item) => ({ id: `${client.id}-${item.type}`, client, item, days }));
      })
      .sort((a, b) => (a.days ?? 999) - (b.days ?? 999));
  }, [clients]);

  const partnerSummaries = useMemo(() => {
    const map = new Map();
    clients.forEach((client) => {
      const partner = client.partnerName?.trim() || "Không có đối tác";
      const current = map.get(partner) || { partner, clientCount: 0, totalCommission: 0, totalRevenue: 0 };
      current.clientCount += 1;
      current.totalCommission += parseMoney(client.commissionAmount);
      current.totalRevenue += parseMoney(client.companyRevenue);
      map.set(partner, current);
    });
    return Array.from(map.values()).sort((a, b) => b.totalCommission - a.totalCommission);
  }, [clients]);

  const filteredClients = useMemo(() => {
    return clients.filter((client) => {
      const keyword = safeText(search);
      const matchKeyword =
        safeText(client.name).includes(keyword) ||
        safeText(client.desiredArea).includes(keyword) ||
        safeText(client.desiredStation).includes(keyword) ||
        safeText(client.workStation).includes(keyword) ||
        safeText(client.phone).includes(keyword) ||
        safeText(client.nationality).includes(keyword) ||
        safeText(client.partnerName).includes(keyword) ||
        safeText(client.referralDetail).includes(keyword) ||
        safeText(client.employerCompany).includes(keyword) ||
        safeText(getVisaLabel(client.visaType)).includes(keyword);

      const matchStatus = filterStatus === "all" ? true : client.status === filterStatus;
      const matchLeadSource = filterLeadSource === "all" ? true : client.leadSource === filterLeadSource;
      const matchVisa = filterVisa === "all" ? true : client.visaType === filterVisa;
      return matchKeyword && matchStatus && matchLeadSource && matchVisa;
    });
  }, [clients, search, filterStatus, filterLeadSource, filterVisa]);

  const formRouteSuggestion = useMemo(() => getRouteSuggestion(form.workStation), [form.workStation]);
  const formCommuteAssessment = useMemo(
    () => getCommuteAssessment({ workStation: form.workStation, desiredStation: form.desiredStation, desiredArea: form.desiredArea }),
    [form.workStation, form.desiredStation, form.desiredArea]
  );

  function resetForm() {
    setForm(defaultForm);
    setEditingId(null);
  }

  async function markCalendarLinked(clientId) {
    if (!session || !supabase) return;
    const { data, error } = await supabase
      .from("clients")
      .update({ calendar_linked: true })
      .eq("id", clientId)
      .select()
      .single();

    if (error) {
      console.error(error);
      setAppError("Không cập nhật được trạng thái Google Calendar trên Supabase.");
      return;
    }

    setClients((prev) => prev.map((c) => (c.id === clientId ? normalizeClient(data) : c)));
    if (editingId === clientId) {
      setForm((prev) => ({ ...prev, calendarLinked: true }));
    }
  }

  async function handleSubmit(e) {
    e.preventDefault();
    if (!session || !supabase) return;
    setSaving(true);
    setAppError("");

    const payload = toDbClientPayload(form, session.user.id);

    if (editingId) {
      const { data, error } = await supabase
        .from("clients")
        .update(payload)
        .eq("id", editingId)
        .select()
        .single();

      if (error) {
        console.error(error);
        setAppError("Không lưu được thay đổi lên Supabase.");
        setSaving(false);
        return;
      }

      setClients((prev) => prev.map((c) => (c.id === editingId ? normalizeClient(data) : c)));
    } else {
      const { data, error } = await supabase
        .from("clients")
        .insert(payload)
        .select()
        .single();

      if (error) {
        console.error(error);
        setAppError("Không tạo được khách hàng mới trên Supabase.");
        setSaving(false);
        return;
      }

      setClients((prev) => [normalizeClient(data), ...prev]);
    }

    setSaving(false);
    resetForm();
    setDialogOpen(false);
  }

  function handleEdit(client) {
    setForm({
      ...defaultForm,
      ...client,
      utilities: {
        ...defaultForm.utilities,
        ...(client.utilities || {}),
      },
    });
    setEditingId(client.id);
    setDialogOpen(true);
  }

  async function handleDelete(id) {
    if (!session || !supabase) return;
    const ok = window.confirm("Xóa khách này khỏi Supabase?");
    if (!ok) return;
    const { error } = await supabase.from("clients").delete().eq("id", id);
    if (error) {
      console.error(error);
      setAppError("Không xóa được khách hàng trên Supabase.");
      return;
    }
    setClients((prev) => prev.filter((c) => c.id !== id));
  }

  async function toggleUtility(clientId, key) {
    if (!session || !supabase) return;
    const current = clients.find((client) => client.id === clientId);
    if (!current) return;
    const nextUtilities = {
      ...defaultForm.utilities,
      ...(current.utilities || {}),
      [key]: !(current.utilities || {})[key],
    };

    const { data, error } = await supabase
      .from("clients")
      .update({ utilities: nextUtilities })
      .eq("id", clientId)
      .select()
      .single();

    if (error) {
      console.error(error);
      setAppError("Không cập nhật được điện / nước / gas trên Supabase.");
      return;
    }

    setClients((prev) => prev.map((client) => (client.id === clientId ? normalizeClient(data) : client)));
    if (editingId === clientId) setForm(normalizeClient(data));
  }

  function requestPermission() {
    if (!("Notification" in window)) return;
    Notification.requestPermission();
  }

  function exportClientsToExcel() {
    const rows = clients.map((client) => {
      const route = getRouteSuggestion(client.workStation);
      const commute = getCommuteAssessment({
        workStation: client.workStation,
        desiredStation: client.desiredStation,
        desiredArea: client.desiredArea,
      });
      return {
        "Tên khách": client.name,
        "Quốc tịch": client.nationality,
        "Visa": getVisaLabel(client.visaType),
        "Công ty làm việc": client.employerCompany,
        "Nguồn khách": getLeadSourceLabel(client.leadSource),
        "Chi tiết giới thiệu / nguồn": client.referralDetail,
        "Đối tác": client.partnerName,
        "Số điện thoại": client.phone,
        "SNS": client.snsLink,
        "Kênh liên hệ chính": client.preferredContact,
        "Khu vực muốn tìm": client.desiredArea,
        "Ga mong muốn": client.desiredStation,
        "Ga đi làm": client.workStation,
        "Tuyến gợi ý": route?.lines?.join(" | ") || "",
        "Khu nên ưu tiên": route?.areas?.join(" | ") || "",
        "Độ thuận tiện đi làm": commute?.label || "",
        "Điểm thuận tiện": commute?.score ?? "",
        "Ghi chú commute": commute?.note || "",
        "Ngân sách": client.budget,
        "Ngày muốn vào nhà": client.desiredMoveInDate,
        "Trạng thái": getStatusLabel(client.status),
        "Ngày nộp hồ sơ": client.applicationDate,
        "Ngày đỗ hồ sơ": client.approvalDate,
        "Ngày ký hợp đồng": client.contractDate,
        "Ngày vào nhà thực tế": client.actualMoveInDate,
        "Hoa hồng trả đối tác": parseMoney(client.commissionAmount),
        "Doanh thu từ khách": parseMoney(client.companyRevenue),
        "Ngày trả hoa hồng": client.commissionPaidDate,
        "Điện": client.utilities?.electricity ? "Xong" : "Chưa",
        "Nước": client.utilities?.water ? "Xong" : "Chưa",
        "Gas": client.utilities?.gas ? "Xong" : "Chưa",
        "Đã gắn lịch Google": client.calendarLinked ? "Có" : "Chưa",
        "Ghi chú": client.notes,
      };
    });

    const worksheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Clients");
    XLSX.writeFile(workbook, "danh-sach-khach-bds-nhat.xlsx");
  }

  async function createGoogleCalendarForMoveIn(client) {
    if (!client.actualMoveInDate) return;
    const route = getRouteSuggestion(client.workStation);
    const commute = getCommuteAssessment({
      workStation: client.workStation,
      desiredStation: client.desiredStation,
      desiredArea: client.desiredArea,
    });
    const url = buildGoogleCalendarUrl({
      title: `Khách ${client.name} vào nhà`,
      details: `Khách: ${client.name}
Visa: ${getVisaLabel(client.visaType)}
Công ty: ${client.employerCompany || "-"}
Khu vực: ${client.desiredArea || "-"}
Ga mong muốn: ${client.desiredStation || "-"}
Ga đi làm: ${client.workStation || "-"}
Tuyến gợi ý: ${route?.lines?.join(", ") || "-"}
Độ thuận tiện: ${commute?.label || "-"}${commute?.score !== null && commute?.score !== undefined ? ` (${commute.score}/100)` : ""}
Ghi chú: ${client.notes || "-"}`,
      dateStr: client.actualMoveInDate,
      hour: 9,
    });
    window.open(url, "_blank");
    await markCalendarLinked(client.id);
  }

  async function createGoogleCalendarForReminder(client, item) {
    if (!client.actualMoveInDate) return;
    const commute = getCommuteAssessment({
      workStation: client.workStation,
      desiredStation: client.desiredStation,
      desiredArea: client.desiredArea,
    });
    const url = buildGoogleCalendarUrl({
      title: `${item.label} cho khách ${client.name}`,
      details: `Nhắc xử lý ${item.label.toLowerCase()} trước ngày khách vào nhà.
Khách: ${client.name}
Visa: ${getVisaLabel(client.visaType)}
Ngày vào nhà: ${formatDate(client.actualMoveInDate)}
Đối tác: ${client.partnerName || "-"}
Độ thuận tiện commute: ${commute?.label || "-"}`,
      dateStr: client.actualMoveInDate,
      hour: item.hour || 9,
    });
    window.open(url, "_blank");
    await markCalendarLinked(client.id);
  }

  async function handleSendMagicLink(e) {
    e.preventDefault();
    if (!supabase || !isSupabaseConfigured) return;
    setAuthMessage("");
    setAppError("");
    const email = authEmail.trim();
    if (!email) {
      setAuthMessage("Nhập email trước khi gửi magic link.");
      return;
    }

    const { error } = await supabase.auth.signInWithOtp({
      email,
      options: {
        emailRedirectTo: window.location.origin,
      },
    });

    if (error) {
      console.error(error);
      setAuthMessage("Không gửi được email đăng nhập. Kiểm tra cấu hình Auth của Supabase.");
      return;
    }

    setAuthMessage("Đã gửi email đăng nhập. Hãy mở hộp thư và bấm vào link để vào app.");
  }

  async function handleLogout() {
    if (!supabase) return;
    const { error } = await supabase.auth.signOut();
    if (error) {
      console.error(error);
      setAppError("Không đăng xuất được.");
    }
  }

  if (!isSupabaseConfigured) {
    return (
      <div className="page">
        <div className="container">
          <div className="card" style={{ maxWidth: 860, margin: "40px auto" }}>
            <div className="app-chip"><Home size={14} /> CRM bất động sản Nhật Bản</div>
            <h1 style={{ marginBottom: 12 }}>Cần cấu hình Supabase trước khi dùng</h1>
            <p className="subtext">App này đã chuyển sang dùng Supabase để lưu dữ liệu. Hãy tạo file <code>.env</code> hoặc thêm biến môi trường trên Netlify.</p>
            <div className="notes-box" style={{ marginTop: 18 }}>
              <div className="notes-title"><FileCheck size={16} /> Biến môi trường cần có</div>
              <div className="small-muted">VITE_SUPABASE_URL</div>
              <div className="small-muted">VITE_SUPABASE_ANON_KEY</div>
            </div>
            <div className="notes-box">
              <div className="notes-title"><Bell size={16} /> Làm tiếp như sau</div>
              <div className="small-muted">1. Tạo project trên Supabase.</div>
              <div className="small-muted">2. Chạy file <code>supabase/schema.sql</code> trong SQL Editor.</div>
              <div className="small-muted">3. Thêm 2 biến môi trường vào Netlify hoặc file .env.local.</div>
              <div className="small-muted">4. Deploy lại site.</div>
            </div>
          </div>
        </div>
      </div>
    );
  }

  if (authLoading) {
    return (
      <div className="page">
        <div className="container">
          <div className="empty-state" style={{ marginTop: 48 }}>
            <Bell size={28} />
            <div>Đang kết nối Supabase...</div>
          </div>
        </div>
      </div>
    );
  }

  if (!session) {
    return (
      <div className="page">
        <div className="container">
          <div className="card auth-card">
            <div className="app-chip"><Home size={14} /> CRM bất động sản Nhật Bản</div>
            <h1>Đăng nhập để dùng app</h1>
            <p className="subtext">Dữ liệu sẽ được lưu trên Supabase. Bạn đăng nhập bằng email magic link để dữ liệu không bị mất khi đổi máy hoặc đổi trình duyệt.</p>
            <form onSubmit={handleSendMagicLink} className="auth-form">
              <TextField label="Email đăng nhập" value={authEmail} onChange={setAuthEmail} placeholder="you@example.com" type="email" required />
              <button className="button primary" type="submit">Gửi magic link</button>
            </form>
            {authMessage ? <div className="auth-message">{authMessage}</div> : null}
            <div className="notes-box">
              <div className="notes-title"><FileCheck size={16} /> Mẹo khi cấu hình Supabase Auth</div>
              <div className="small-muted">• Trong Supabase Auth, thêm URL của Netlify vào Site URL.</div>
              <div className="small-muted">• Thêm <code>http://localhost:5173</code> vào Redirect URLs để test local.</div>
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="page">
      <div className="container">
        <div className="header">
          <div>
            <div className="app-chip"><Home size={14} /> CRM bất động sản Nhật Bản</div>
            <h1>Quản lý khách thuê nhà / mua nhà</h1>
            <p className="subtext">Theo dõi khách hàng, visa, quốc tịch, công ty làm việc, nguồn khách, ga đi làm, hoa hồng, ngày vào nhà, và nhắc việc mở điện nước gas trước khi khách chuyển vào.</p>
            <div className="small-muted" style={{ marginTop: 8 }}>Đăng nhập: {session.user.email}</div>
          </div>

          <div className="header-actions">
            <button className="button secondary" onClick={requestPermission}><Bell size={16} /> Bật thông báo</button>
            <button className="button secondary" onClick={exportClientsToExcel}><Download size={16} /> Xuất Excel</button>
            <button className="button secondary" onClick={loadClients}><FileCheck size={16} /> Tải lại dữ liệu</button>
            <button className="button secondary" onClick={handleLogout}>Đăng xuất</button>
            <button className="button primary" onClick={() => { resetForm(); setDialogOpen(true); }}><Plus size={16} /> Thêm khách mới</button>
          </div>
        </div>

        {appError ? <div className="error-banner">{appError}</div> : null}
        {dataLoading ? <div className="info-banner">Đang tải dữ liệu từ Supabase...</div> : null}

        <div className="stats-grid">
          <StatCard title="Tổng khách hàng" value={stats.total} icon={Users} hint="Toàn bộ khách bạn đang theo dõi" />
          <StatCard title="Khách đã đỗ hồ sơ" value={stats.approved} icon={FileCheck} hint="Bao gồm đỗ hồ sơ / ký HĐ / đã vào nhà" />
          <StatCard title="Sắp vào nhà" value={stats.movingSoon} icon={CalendarDays} hint="Trong vòng 7 ngày tới" />
          <StatCard title="Cần xử lý điện nước gas" value={stats.needUtilityAction} icon={Bell} hint="Có nhắc việc chưa hoàn tất" />
          <StatCard title="Tổng hoa hồng đối tác" value={formatYen(stats.totalCommission)} icon={HandCoins} hint="Tổng đã nhập theo từng khách" />
          <StatCard title="Đã phân loại visa" value={stats.visaTracked} icon={UserRoundPlus} hint="Số khách đã nhập loại visa" />
          <StatCard title="Commute đi thẳng" value={stats.directFriendly} icon={Train} hint="Khách có tuyến đi làm đẹp" />
        </div>

        <div className="tabs">
          <button className={`tab ${activeTab === "clients" ? "active" : ""}`} onClick={() => setActiveTab("clients")}>Danh sách khách</button>
          <button className={`tab ${activeTab === "reminders" ? "active" : ""}`} onClick={() => setActiveTab("reminders")}>Nhắc việc</button>
          <button className={`tab ${activeTab === "commissions" ? "active" : ""}`} onClick={() => setActiveTab("commissions")}>Hoa hồng & đối tác</button>
        </div>

        {activeTab === "clients" && (
          <div className="card">
            <div className="section-head">
              <div>
                <h2>Quản lý khách hàng</h2>
                <div className="small-muted">Dữ liệu đang lưu trên Supabase và chỉ hiện cho tài khoản đã đăng nhập.</div>
              </div>
              <div className="filters">
                <div className="search-box">
                  <Search size={16} />
                  <input className="search-input" placeholder="Tìm theo tên / ga / công ty / visa / đối tác" value={search} onChange={(e) => setSearch(e.target.value)} />
                </div>
                <select className="input small" value={filterStatus} onChange={(e) => setFilterStatus(e.target.value)}>
                  <option value="all">Tất cả trạng thái</option>
                  {statusOptions.map((status) => <option key={status.value} value={status.value}>{status.label}</option>)}
                </select>
                <select className="input small" value={filterLeadSource} onChange={(e) => setFilterLeadSource(e.target.value)}>
                  <option value="all">Tất cả nguồn</option>
                  {leadSourceOptions.map((source) => <option key={source.value} value={source.value}>{source.label}</option>)}
                </select>
                <select className="input small" value={filterVisa} onChange={(e) => setFilterVisa(e.target.value)}>
                  <option value="all">Tất cả visa</option>
                  {visaOptions.map((visa) => <option key={visa.value} value={visa.value}>{visa.label}</option>)}
                </select>
              </div>
            </div>

            {filteredClients.length === 0 ? (
              <div className="empty-state">
                <Users size={32} />
                <div>{clients.length === 0 ? "Chưa có dữ liệu khách hàng" : "Không có khách nào khớp bộ lọc"}</div>
                <div className="small-muted">Bấm “Thêm khách mới” để tạo khách hàng đầu tiên trên Supabase.</div>
              </div>
            ) : (
              <div className="stack">
                {filteredClients.map((client) => {
                  const days = diffInDays(client.actualMoveInDate);
                  const remindersForClient = reminderItems(client);
                  const route = getRouteSuggestion(client.workStation);
                  const commute = getCommuteAssessment({
                    workStation: client.workStation,
                    desiredStation: client.desiredStation,
                    desiredArea: client.desiredArea,
                  });
                  const commuteTheme = getCommuteTheme(commute?.level);
                  return (
                    <motion.div key={client.id} initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} className="client-card">
                      <div className="client-main">
                        <div className="client-top">
                          <div>
                            <div className="client-name">{client.name}</div>
                            <div className="badge-row" style={{ marginTop: 10 }}>
                              <BadgePill>{getStatusLabel(client.status)}</BadgePill>
                              {client.nationality ? <BadgePill>{client.nationality}</BadgePill> : null}
                              <BadgePill className="badge-violet">{getVisaLabel(client.visaType)}</BadgePill>
                              <BadgePill className="badge-sky">{getLeadSourceLabel(client.leadSource)}</BadgePill>
                              {client.calendarLinked ? <BadgePill className="badge-green">Google Calendar</BadgePill> : null}
                            </div>
                          </div>
                        </div>

                        <div className="info-grid">
                          <Info icon={Building2} label="Visa / Công ty làm việc" value={`${getVisaLabel(client.visaType)}${client.employerCompany ? ` / ${client.employerCompany}` : ""}`} />
                          <Info icon={MapPin} label="Khu vực / Ga muốn tìm" value={`${client.desiredArea || "-"}${client.desiredStation ? ` / ${client.desiredStation}` : ""}`} />
                          <Info icon={Train} label="Ga đi làm" value={client.workStation || "-"} />
                          <Info icon={CalendarDays} label="Muốn vào nhà" value={formatDate(client.desiredMoveInDate)} />
                          <Info icon={Phone} label="Liên hệ" value={client.phone || client.preferredContact || "-"} />
                          <Info icon={UserRoundPlus} label="Nguồn khách" value={`${getLeadSourceLabel(client.leadSource)}${client.referralDetail ? ` / ${client.referralDetail}` : ""}`} />
                          <Info icon={Building2} label="Đối tác" value={client.partnerName || "-"} />
                          <Info icon={LinkIcon} label="SNS" value={client.snsLink ? <a href={client.snsLink} target="_blank" rel="noreferrer">{client.snsLink}</a> : "-"} />
                        </div>

                        {route ? (
                          <div className="route-box">
                            <div className="route-title"><Train size={16} /> Tuyến tàu thuận tiện theo ga đi làm</div>
                            <div className="small-muted">Ga làm việc: {route.stationLabel}</div>
                            <div className="badge-row" style={{ marginTop: 10 }}>
                              {route.lines.map((line) => <BadgePill key={line} className="badge-white">{line}</BadgePill>)}
                            </div>
                            <div className="small-muted" style={{ marginTop: 10 }}>Khu nên ưu tiên:</div>
                            <div className="badge-row" style={{ marginTop: 10 }}>
                              {route.areas.map((area) => <BadgePill key={area} className="badge-green">{area}</BadgePill>)}
                            </div>
                            <div style={{ marginTop: 12 }}><CommuteScorePanel assessment={commute} /></div>
                            <div className="small-muted" style={{ marginTop: 12 }}>{route.note}</div>
                          </div>
                        ) : null}

                        <div className="mini-grid">
                          <MiniCard label="Đỗ hồ sơ" value={formatDate(client.approvalDate)} />
                          <MiniCard label="Ngày vào nhà" value={`${formatDate(client.actualMoveInDate)}${days !== null && client.actualMoveInDate ? days > 0 ? ` (còn ${days} ngày)` : days === 0 ? " (hôm nay)" : ` (đã qua ${Math.abs(days)} ngày)` : ""}`} />
                          <MiniCard label="Hoa hồng trả đối tác" value={formatYen(client.commissionAmount)} />
                          <MiniCard label="Doanh thu từ khách" value={formatYen(client.companyRevenue)} />
                        </div>

                        {client.notes ? (
                          <div className="notes-box">
                            <div className="notes-title"><StickyNote size={16} /> Ghi chú</div>
                            <div style={{ whiteSpace: "pre-wrap" }}>{client.notes}</div>
                          </div>
                        ) : null}

                        {client.actualMoveInDate ? (
                          <div className="action-row">
                            <button className="button secondary" onClick={() => createGoogleCalendarForMoveIn(client)}><ExternalLink size={16} /> Tạo lịch vào nhà trên Google Calendar</button>
                            {remindersForClient.map((r) => (
                              <button key={r.type} className="button secondary" onClick={() => createGoogleCalendarForReminder(client, r)}><ExternalLink size={16} /> {r.label}</button>
                            ))}
                          </div>
                        ) : null}

                        {["approved", "contracted", "moved_in"].includes(client.status) ? (
                          <div className="utility-box">
                            <div className="route-title"><CheckCircle2 size={16} /> Theo dõi mở điện / nước / gas</div>
                            <div className="check-grid">
                              <label className="check-card"><input type="checkbox" checked={!!client.utilities?.electricity} onChange={() => toggleUtility(client.id, "electricity")} /> Mở điện</label>
                              <label className="check-card"><input type="checkbox" checked={!!client.utilities?.water} onChange={() => toggleUtility(client.id, "water")} /> Mở nước</label>
                              <label className="check-card"><input type="checkbox" checked={!!client.utilities?.gas} onChange={() => toggleUtility(client.id, "gas")} /> Mở gas</label>
                            </div>
                            {commute ? (
                              <div className="badge-row" style={{ marginTop: 12 }}>
                                <BadgePill className={commuteTheme.badge}>{commute.label}</BadgePill>
                              </div>
                            ) : null}
                          </div>
                        ) : null}
                      </div>

                      <div className="side-actions">
                        <button className="button secondary full" onClick={() => handleEdit(client)}><Pencil size={16} /> Sửa</button>
                        <button className="button secondary full" onClick={() => handleDelete(client.id)}><Trash2 size={16} /> Xóa</button>
                      </div>
                    </motion.div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {activeTab === "reminders" && (
          <div className="card">
            <div className="section-head"><h2>Danh sách nhắc việc trước ngày vào nhà</h2></div>
            {reminders.length === 0 ? (
              <div className="empty-state">
                <Bell size={32} />
                <div>Hiện chưa có nhắc việc nào</div>
                <div className="small-muted">Khi khách có ngày vào nhà và chưa mở điện/nước/gas, mục này sẽ tự hiện.</div>
              </div>
            ) : (
              <div className="stack">
                {reminders.map((reminder) => {
                  const Icon = reminder.item.icon;
                  return (
                    <div key={reminder.id} className="list-card">
                      <div className="list-left">
                        <div className="icon-box warn"><Icon size={20} /></div>
                        <div>
                          <div className="client-name">{reminder.item.label} cho khách {reminder.client.name}</div>
                          <div className="small-muted">Ngày vào nhà: {formatDate(reminder.client.actualMoveInDate)}{typeof reminder.days === "number" ? reminder.days > 0 ? ` · còn ${reminder.days} ngày` : reminder.days === 0 ? " · hôm nay" : ` · đã qua ${Math.abs(reminder.days)} ngày` : ""}</div>
                          <div className="small-muted">Visa: {getVisaLabel(reminder.client.visaType)}</div>
                          <div className="small-muted">Đối tác: {reminder.client.partnerName || "-"}</div>
                        </div>
                      </div>
                      <div className="action-row">
                        <button className="button secondary" onClick={() => handleEdit(reminder.client)}>Xem khách</button>
                        <button className="button secondary" onClick={() => createGoogleCalendarForReminder(reminder.client, reminder.item)}><ExternalLink size={16} /> Google Calendar</button>
                        <button className="button primary" onClick={() => toggleUtility(reminder.client.id, reminder.item.type)}>Đánh dấu xong</button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {activeTab === "commissions" && (
          <div className="two-col">
            <div className="card">
              <div className="section-head"><h2>Tổng hợp theo đối tác</h2></div>
              {partnerSummaries.length === 0 ? (
                <div className="empty-state small-muted">Chưa có dữ liệu hoa hồng hoặc đối tác.</div>
              ) : (
                <div className="stack">
                  {partnerSummaries.map((partner) => (
                    <div key={partner.partner} className="list-card column">
                      <div className="between">
                        <div>
                          <div className="client-name">{partner.partner}</div>
                          <div className="small-muted">{partner.clientCount} khách</div>
                        </div>
                        <BadgePill className="badge-amber">{formatYen(partner.totalCommission)}</BadgePill>
                      </div>
                      <div className="mini-grid two">
                        <MiniCard label="Tổng hoa hồng" value={formatYen(partner.totalCommission)} />
                        <MiniCard label="Tổng doanh thu" value={formatYen(partner.totalRevenue)} />
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="card">
              <div className="section-head"><h2>Danh sách khách có hoa hồng</h2></div>
              {clients.length === 0 ? (
                <div className="empty-state small-muted">Chưa có khách hàng nào.</div>
              ) : (
                <div className="stack">
                  {clients.map((client) => {
                    const commute = getCommuteAssessment({ workStation: client.workStation, desiredStation: client.desiredStation, desiredArea: client.desiredArea });
                    const theme = getCommuteTheme(commute?.level);
                    return (
                      <div key={client.id} className="list-card column">
                        <div className="between wrap">
                          <div>
                            <div className="client-name">{client.name}</div>
                            <div className="small-muted">{client.partnerName || "Không có đối tác"} · {getLeadSourceLabel(client.leadSource)} · {getVisaLabel(client.visaType)}</div>
                          </div>
                          <div className="badge-row">
                            {commute ? <BadgePill className={theme.badge}>{commute.label}</BadgePill> : null}
                            <BadgePill>{formatYen(client.commissionAmount)}</BadgePill>
                            <BadgePill className="badge-green">{formatYen(client.companyRevenue)}</BadgePill>
                          </div>
                        </div>
                        <div className="mini-grid four">
                          <MiniCard label="Hoa hồng trả đối tác" value={formatYen(client.commissionAmount)} />
                          <MiniCard label="Doanh thu từ khách" value={formatYen(client.companyRevenue)} />
                          <MiniCard label="Ngày trả hoa hồng" value={formatDate(client.commissionPaidDate)} />
                          <MiniCard label="Điểm commute" value={commute?.score != null ? `${commute.score}/100` : "-"} />
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
        )}

        <div className="three-col">
          <div className="card">
            <h3>Supabase lưu dữ liệu</h3>
            <ul className="clean-list">
              <li>Dữ liệu khách được lưu trên database Supabase thay vì localStorage.</li>
              <li>Mỗi người đăng nhập chỉ thấy dữ liệu của chính họ nhờ RLS policy.</li>
              <li>Đổi máy hoặc đổi trình duyệt vẫn còn dữ liệu sau khi đăng nhập lại.</li>
            </ul>
          </div>
          <div className="card">
            <h3>Tuyến tàu thuận tiện</h3>
            <ul className="clean-list">
              <li>App đã mở rộng preset cho nhiều ga lớn vùng Kanto mà bạn hay gặp khi tìm nhà.</li>
              <li>Có chấm điểm commute theo 3 mức: đi thẳng, đổi 1 lần, đổi 2 lần trở lên.</li>
              <li>Đây là chấm điểm heuristic để sàng nhanh, vẫn nên check lại tuyến thực tế khi chốt nhà.</li>
            </ul>
          </div>
          <div className="card">
            <h3>Netlify + Google Calendar</h3>
            <ul className="clean-list">
              <li>Deploy frontend lên Netlify, lưu dữ liệu bằng Supabase.</li>
              <li>File Excel có thêm điểm thuận tiện đi làm và ghi chú commute.</li>
              <li>Khi tạo lịch, app chèn thông tin visa, công ty, tuyến gợi ý và mức commute.</li>
            </ul>
          </div>
        </div>
      </div>

      <Modal open={dialogOpen} onClose={() => { if (!saving) setDialogOpen(false); }} title={editingId ? "Sửa thông tin khách" : "Thêm khách mới"}>
        <form onSubmit={handleSubmit} className="form-grid">
          <TextField label="Tên khách" value={form.name} onChange={(value) => setForm({ ...form, name: value })} placeholder="Ví dụ: Nguyễn Văn A" required />
          <TextField label="Quốc tịch" value={form.nationality} onChange={(value) => setForm({ ...form, nationality: value })} placeholder="Việt Nam / Nepal / Myanmar..." />
          <SelectField label="Loại visa" value={form.visaType} onChange={(value) => setForm({ ...form, visaType: value })} options={visaOptions} />
          <TextField label="Công ty làm việc" value={form.employerCompany} onChange={(value) => setForm({ ...form, employerCompany: value })} placeholder="Ví dụ: kaigo法人 / factory / nhà hàng" />
          <SelectField label="Nguồn khách" value={form.leadSource} onChange={(value) => setForm({ ...form, leadSource: value })} options={leadSourceOptions} />
          <TextField label="Chi tiết giới thiệu / nguồn" value={form.referralDetail} onChange={(value) => setForm({ ...form, referralDetail: value })} placeholder="Ví dụ: khách cũ giới thiệu / group FB / video TikTok" />
          <TextField label="Tên đối tác" value={form.partnerName} onChange={(value) => setForm({ ...form, partnerName: value })} placeholder="Ví dụ: shien / 法人 / nghiệp đoàn" />
          <TextField label="Link SNS" value={form.snsLink} onChange={(value) => setForm({ ...form, snsLink: value })} placeholder="Facebook / LINE / Instagram" />
          <TextField label="Số điện thoại" value={form.phone} onChange={(value) => setForm({ ...form, phone: value })} placeholder="090-xxxx-xxxx" />
          <TextField label="Kênh liên hệ chính" value={form.preferredContact} onChange={(value) => setForm({ ...form, preferredContact: value })} placeholder="LINE / Facebook / Zalo" />
          <TextField label="Khu vực muốn tìm" value={form.desiredArea} onChange={(value) => setForm({ ...form, desiredArea: value })} placeholder="Ví dụ: Adachi-ku, Chiba, Saitama" />
          <TextField label="Ga mong muốn" value={form.desiredStation} onChange={(value) => setForm({ ...form, desiredStation: value })} placeholder="Ví dụ: Nishi-Kawaguchi / Matsudo" />
          <TextField label="Ga đi làm của khách" value={form.workStation} onChange={(value) => setForm({ ...form, workStation: value })} placeholder="Ví dụ: Shinagawa / Osaki / Ueno / 大崎" />
          <TextField label="Ngân sách" value={form.budget} onChange={(value) => setForm({ ...form, budget: value })} placeholder="Ví dụ: 5万〜7万" />
          {formRouteSuggestion ? (
            <div className="full-span route-box">
              <div className="route-title"><Train size={16} /> Gợi ý tuyến tàu theo ga đi làm</div>
              <div className="small-muted">Ga làm việc: {formRouteSuggestion.stationLabel}</div>
              <div className="badge-row" style={{ marginTop: 10 }}>
                {formRouteSuggestion.lines.map((line) => <BadgePill key={line} className="badge-white">{line}</BadgePill>)}
              </div>
              <div className="small-muted" style={{ marginTop: 10 }}>Khu nên ưu tiên:</div>
              <div className="badge-row" style={{ marginTop: 10 }}>
                {formRouteSuggestion.areas.map((area) => <BadgePill key={area} className="badge-green">{area}</BadgePill>)}
              </div>
              <div style={{ marginTop: 12 }}><CommuteScorePanel assessment={formCommuteAssessment} /></div>
              <div className="small-muted" style={{ marginTop: 12 }}>{formRouteSuggestion.note}</div>
            </div>
          ) : null}
          <TextField label="Ngày khách muốn vào nhà" type="date" value={form.desiredMoveInDate} onChange={(value) => setForm({ ...form, desiredMoveInDate: value })} />
          <SelectField label="Trạng thái" value={form.status} onChange={(value) => setForm({ ...form, status: value })} options={statusOptions} />
          <TextField label="Ngày nộp hồ sơ" type="date" value={form.applicationDate} onChange={(value) => setForm({ ...form, applicationDate: value })} />
          <TextField label="Ngày đỗ hồ sơ" type="date" value={form.approvalDate} onChange={(value) => setForm({ ...form, approvalDate: value })} />
          <TextField label="Ngày ký hợp đồng" type="date" value={form.contractDate} onChange={(value) => setForm({ ...form, contractDate: value })} />
          <TextField label="Ngày vào nhà thực tế" type="date" value={form.actualMoveInDate} onChange={(value) => setForm({ ...form, actualMoveInDate: value })} />
          <TextField label="Hoa hồng trả đối tác (¥)" value={form.commissionAmount} onChange={(value) => setForm({ ...form, commissionAmount: value })} placeholder="Ví dụ: 20000" />
          <TextField label="Doanh thu từ khách (¥)" value={form.companyRevenue} onChange={(value) => setForm({ ...form, companyRevenue: value })} placeholder="Ví dụ: 50000" />
          <TextField label="Ngày trả hoa hồng" type="date" value={form.commissionPaidDate} onChange={(value) => setForm({ ...form, commissionPaidDate: value })} />
          <div>
            <label className="field-label">Đã gắn với Google Calendar</label>
            <div className="readonly-box">{form.calendarLinked ? "Đã tạo lịch" : "Chưa tạo lịch"}</div>
          </div>
          <div className="full-span">
            <label className="field-label">Ghi chú</label>
            <textarea className="textarea" rows="4" value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} placeholder="Ví dụ: muốn gần ga, đi làm ở Shinagawa, cần nhà đầu vào thấp, đã hỏi bảo lãnh GTN/Casa..." />
          </div>
          <div className="full-span modal-actions">
            <button type="button" className="button secondary" onClick={() => setDialogOpen(false)} disabled={saving}>Hủy</button>
            <button type="submit" className="button primary" disabled={saving}>{saving ? "Đang lưu..." : editingId ? "Lưu thay đổi" : "Tạo khách hàng"}</button>
          </div>
        </form>
      </Modal>
    </div>
  );
}
