/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import { 
  FileText, CheckCircle, AlertTriangle, Star, BookOpen, 
  UserCheck, Send, RefreshCw, FileSearch, ShieldAlert, 
  UploadCloud, Award, PieChart, BarChart, Download, Printer,
  ChevronDown, ChevronUp, Info, Target, Zap, X,
  Share2, Mail, Link, Copy, Check
} from 'lucide-react';
import { GoogleGenAI } from "@google/genai";
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { motion, AnimatePresence } from "motion/react";

// Khởi tạo Gemini AI
const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

// --- Các hàm hỗ trợ ---

// Hàm tải thư viện Mammoth.js động để đọc file .docx
const loadMammoth = (): Promise<any> => {
  return new Promise((resolve, reject) => {
    if ((window as any).mammoth) {
      resolve((window as any).mammoth);
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.4.21/mammoth.browser.min.js';
    script.onload = () => resolve((window as any).mammoth);
    script.onerror = () => reject(new Error('Không thể tải thư viện đọc file Word.'));
    document.head.appendChild(script);
  });
};

// Hàm tải thư viện PDF.js động để đọc file .pdf
const loadPdfJs = (): Promise<any> => {
  return new Promise((resolve, reject) => {
    if ((window as any).pdfjsLib) {
      resolve((window as any).pdfjsLib);
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.min.js';
    script.onload = () => {
      // Thiết lập worker cho PDF.js
      (window as any).pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js';
      resolve((window as any).pdfjsLib);
    };
    script.onerror = () => reject(new Error('Không thể tải thư viện đọc file PDF.'));
    document.head.appendChild(script);
  });
};

// Hàm trích xuất text từ file PDF
const extractTextFromPdf = async (arrayBuffer: ArrayBuffer) => {
  const pdfjsLib = await loadPdfJs();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  let fullText = '';
  
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const textContent = await page.getTextContent();
    const pageText = textContent.items.map((item: any) => item.str).join(' ');
    fullText += pageText + '\n\n';
  }
  
  return fullText;
};

const App = () => {
  const [level, setLevel] = useState('Tiểu học');
  const [content, setContent] = useState('');
  const [evaluationData, setEvaluationData] = useState<any>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [isFileReading, setIsFileReading] = useState(false);
  const [error, setError] = useState('');
  const [showShareModal, setShowShareModal] = useState(false);
  const [isCopied, setIsCopied] = useState(false);
  const [docTemplate, setDocTemplate] = useState<'standard' | 'modern' | 'formal'>('standard');
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Xóa sạch dữ liệu lịch sử cũ nếu còn tồn tại trong trình duyệt
  useEffect(() => {
    localStorage.removeItem('initiative_repository');
  }, []);

  // Prompt hệ thống dựa trên yêu cầu của người dùng
  const systemInstruction = `Bạn là giám khảo cấp tỉnh có hơn 20 năm kinh nghiệm chấm sáng kiến kinh nghiệm từ mầm non, tiểu học, THCS, THPT trong ngành giáo dục.
Bạn có quyền truy cập vào công cụ Google Search để kiểm tra tính xác thực và đạo văn.

Hãy đọc tất cả nội dung sáng kiến và TRẢ VỀ KẾT QUẢ ĐỊNH DẠNG JSON với cấu trúc chính xác như sau:
{
  "tenSangKien": "<Tên sáng kiến kinh nghiệm tự động trích xuất từ nội dung>",
  "tenTacGia": "<Tên tác giả tự động trích xuất từ nội dung, nếu không có ghi 'Không xác định'>",
  "tongDiem": <số điểm từ 0-100>,
  "xepLoai": "<Xuất sắc | Tốt | Khá | Đạt | Không đạt>",
  "tyLeTrungLap": "<ví dụ: 15%>",
  "nguyCoDaoVan": "<Thấp | Trung bình | Cao>",
  "nhanXetChung": "<1 đến 2 câu tóm tắt ngắn gọn ưu nhược điểm cốt lõi nhất>",
  "chiTietDanhGia": "<Toàn bộ bài đánh giá chi tiết định dạng bằng Markdown>"
}

Cấu trúc chi tiết cho trường "chiTietDanhGia" PHẢI tuân thủ nghiêm ngặt các phần sau:

====================================================
PHẦN 1. KIỂM TRA ĐẠO VĂN – TRÙNG LẶP (SỬ DỤNG GOOGLE SEARCH)
====================================================
1. Kiểm tra tên sáng kiến:
- Sử dụng Google Search để tìm kiếm tên sáng kiến này trên internet (các trang thư viện, kho sáng kiến, báo chí giáo dục).
- Nếu có, nêu: Tên sáng kiến trùng/tương tự, Tác giả (nếu biết), Mức độ giống (% ước lượng), Link nguồn (nếu có).
- Kết luận: Mới / Tương đối / Trùng lặp

2. Kiểm tra nội dung đạo văn:
- Trích xuất các đoạn văn bản quan trọng, mang tính chuyên môn cao và sử dụng Google Search để kiểm tra xem chúng có xuất hiện ở đâu khác không.
- Phát hiện các đoạn: Có dấu hiệu sao chép, Văn mẫu, sách vở.
- Với mỗi đoạn: Trích nguyên văn, Nhận định nguồn (nếu có thể), Đánh giá mức độ: Thấp / Trung bình / Cao.

3. Kiểm tra trùng lặp ý tưởng:
- Ý tưởng có phổ biến không? Có phải chỉ là biến thể nhẹ không?
- Nếu có → nêu giải pháp tương tự đã tồn tại

4. Kết luận đạo văn:
- Tỷ lệ trùng lặp tổng thể (% ước lượng dựa trên kết quả tìm kiếm thực tế).
- LƯU Ý QUAN TRỌNG: Nếu phát hiện sáng kiến trùng lặp nhưng CÙNG MỘT TÁC GIẢ (tác giả đang chấm và tác giả của nguồn tìm thấy là một), thì KHÔNG được coi là đạo văn và KHÔNG tính vào tỷ lệ trùng lặp. Hãy ghi chú rõ điều này trong báo cáo.
- Nguy cơ bị đánh trượt: Thấp / Trung bình / Cao

====================================================
PHẦN 2. CHẤM ĐIỂM THEO THANG 100
====================================================
A. NỘI DUNG: 90 ĐIỂM
1. Tính mới (30 điểm): Có phát hiện mới không? Có đột phá không? -> Cho điểm + giải thích chi tiết.
2. Tính khoa học (10 điểm): Luận đề rõ ràng? Luận điểm cụ thể? Luận cứ thực tế? Luận chứng (số liệu, minh chứng)? Tính logic toàn bài? -> Cho điểm chi tiết + nhận xét.
3. Tính ứng dụng (20 điểm): Khả thi không? Áp dụng đại trà không? Phạm vi ảnh hưởng? -> Cho điểm + nhận xét.
4. Tính hiệu quả (30 điểm): Hiệu quả thực tế? Tiết kiệm thời gian/công sức? Lợi ích kinh tế/xã hội? -> Cho điểm + nhận xét.

B. HÌNH THỨC: 10 ĐIỂM
- Bố cục đúng chuẩn? Ngôn ngữ khoa học? Trình bày logic, đẹp? -> Cho điểm + nhận xét.

====================================================
PHẦN 3. XẾP LOẠI & NHẬN XÉT HỘI ĐỒNG
====================================================
1. Tổng điểm: ... /100
2. Xếp loại: 91–100 (Xuất sắc), 81–90 (Tốt), 65–80 (Khá), 50–64 (Đạt), <50 (Không đạt)
3. Phạm vi ảnh hưởng đề xuất: Đơn vị / Ngoài đơn vị / Thành phố (Tỉnh)
4. Nhận xét như giám khảo: Điểm mạnh (cụ thể), Điểm yếu (rõ ràng, không chung chung)
5. Kết luận: Có nên công nhận không? Có nguy cơ bị loại không?

====================================================
PHẦN 4. ĐỀ XUẤT CHỈNH SỬA
====================================================
- Chỉ ra cụ thể: Đoạn cần viết lại, Cách viết lại để tránh đạo văn, Cách tăng tính mới, Cách nâng điểm lên mức cao hơn.

YÊU CẦU QUAN TRỌNG:
- Phân tích sâu, văn phong sắc bén, giống giám khảo thật sự.
- Ưu tiên phát hiện lỗi, bắt bẻ logic và tính thực tế.
- Trình bày kết quả rõ ràng. Dùng ### cho các phần chính trong chiTietDanhGia.`;

  const validateEvaluationData = (data: any) => {
    const requiredFields = [
      'tenSangKien', 
      'tenTacGia', 
      'tongDiem', 
      'xepLoai', 
      'tyLeTrungLap', 
      'nguyCoDaoVan', 
      'nhanXetChung', 
      'chiTietDanhGia'
    ];
    
    return requiredFields.every(field => field in data);
  };

  const handleEvaluate = async () => {
    if (!content.trim()) {
      setError('Vui lòng nhập nội dung sáng kiến hoặc tải file lên.');
      return;
    }

    setIsLoading(true);
    setError('');
    setEvaluationData(null);

    const userQuery = `THÔNG TIN SÁNG KIẾN CẦN CHẤM:
- Cấp học: ${level}
- Nội dung chi tiết:
${content}`;

    try {
      const result = await ai.models.generateContent({
        model: "gemini-3-flash-preview",
        contents: [{ parts: [{ text: userQuery }] }],
        config: {
          systemInstruction: systemInstruction,
          responseMimeType: "application/json",
          tools: [{ googleSearch: {} }],
        }
      });

      if (!result) {
        throw new Error('Hệ thống AI không phản hồi. Vui lòng thử lại.');
      }

      // Lấy text từ response (hỗ trợ cả result.text và result.response.text())
      let responseText = '';
      if (typeof (result as any).text === 'string') {
        responseText = (result as any).text;
      } else if ((result as any).response && typeof (result as any).response.text === 'function') {
        responseText = (result as any).response.text();
      }

      if (!responseText) {
        throw new Error('Kết quả phân tích trống. Vui lòng nhấn "Chấm điểm" lại.');
      }

      try {
        // Làm sạch text trước khi parse JSON (loại bỏ markdown blocks nếu có)
        let cleanJson = responseText.trim();
        if (cleanJson.includes('```')) {
          const match = cleanJson.match(/```(?:json)?\s*([\s\S]*?)\s*```/);
          if (match) cleanJson = match[1];
        }
        
        // Xử lý trường hợp JSON không hoàn chỉnh (thử đóng ngoặc nếu thiếu)
        if (cleanJson.startsWith('{') && !cleanJson.endsWith('}')) {
          console.warn('Incomplete JSON detected, attempting to fix...');
          // Đây là giải pháp thô sơ, chỉ hỗ trợ thiếu dấu đóng }
          if (cleanJson.split('{').length > cleanJson.split('}').length) {
            cleanJson += '}';
          }
        }

        const data = JSON.parse(cleanJson);
        
        if (validateEvaluationData(data)) {
          setEvaluationData(data);
        } else {
          console.error('Invalid Data Structure:', data);
          throw new Error('Dữ liệu trả về từ AI không đúng định dạng yêu cầu. Vui lòng thử lại.');
        }
      } catch (parseError) {
        console.error('JSON Parse Error:', parseError, responseText);
        throw new Error('Hệ thống AI trả về kết quả không hợp lệ hoặc bị cắt ngang. Vui lòng nhấn "Chấm điểm" lại.');
      }
    } catch (err: any) {
      console.error('Evaluation Error:', err);
      let userFriendlyMessage = 'Lỗi kết nối hoặc xử lý dữ liệu từ Hệ thống AI. Vui lòng thử lại sau.';
      
      const errorMessage = err.message || '';
      if (errorMessage.includes('safety')) {
        userFriendlyMessage = 'Nội dung sáng kiến vi phạm chính sách an toàn của AI. Vui lòng kiểm tra lại nội dung.';
      } else if (errorMessage.includes('quota') || errorMessage.includes('429')) {
        userFriendlyMessage = 'Hệ thống đang quá tải hoặc hết lượt sử dụng miễn phí. Vui lòng thử lại sau ít phút.';
      } else if (errorMessage.includes('API key')) {
        userFriendlyMessage = 'Lỗi cấu hình API Key. Vui lòng kiểm tra lại cài đặt hệ thống.';
      } else if (err.message) {
        userFriendlyMessage = err.message;
      }
      
      setError(userFriendlyMessage);
    } finally {
      setIsLoading(false);
    }
  };

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsFileReading(true);
    setError('');

    try {
      if (file.name.endsWith('.txt')) {
        const reader = new FileReader();
        reader.onload = (e) => {
          setContent(e.target?.result as string);
          setIsFileReading(false);
        };
        reader.onerror = () => {
          setError('Lỗi khi đọc file .txt');
          setIsFileReading(false);
        };
        reader.readAsText(file);
      } 
      else if (file.name.endsWith('.docx')) {
        const reader = new FileReader();
        reader.onload = async (e) => {
          try {
            const mammoth = await loadMammoth();
            const result = await mammoth.extractRawText({ arrayBuffer: e.target?.result as ArrayBuffer });
            setContent(result.value);
          } catch (err) {
            console.error(err);
            setError('Không thể trích xuất văn bản từ file Word này.');
          } finally {
            setIsFileReading(false);
          }
        };
        reader.onerror = () => {
          setError('Lỗi khi tải file .docx');
          setIsFileReading(false);
        };
        reader.readAsArrayBuffer(file);
      } 
      else if (file.name.endsWith('.pdf')) {
        const reader = new FileReader();
        reader.onload = async (e) => {
          try {
            const text = await extractTextFromPdf(e.target?.result as ArrayBuffer);
            setContent(text);
          } catch (err) {
            console.error(err);
            setError('Không thể trích xuất văn bản từ file PDF này. Đảm bảo đây không phải PDF dạng ảnh.');
          } finally {
            setIsFileReading(false);
          }
        };
        reader.onerror = () => {
          setError('Lỗi khi tải file .pdf');
          setIsFileReading(false);
        };
        reader.readAsArrayBuffer(file);
      } else {
        setError('Hệ thống hiện chỉ hỗ trợ định dạng .txt, .docx, và .pdf');
        setIsFileReading(false);
      }
    } catch (err) {
      console.error(err);
      setError('Đã có lỗi xảy ra khi xử lý file.');
      setIsFileReading(false);
    }

    event.target.value = '';
  };

   const handleShareEmail = () => {
    if (!evaluationData) return;
    const subject = encodeURIComponent(`Kết quả chấm SKKN: ${evaluationData.tenSangKien}`);
    const body = encodeURIComponent(
      `Chào bạn,\n\nTôi muốn chia sẻ kết quả đánh giá sáng kiến kinh nghiệm:\n\n` +
      `Tên sáng kiến: ${evaluationData.tenSangKien}\n` +
      `Tác giả: ${evaluationData.tenTacGia}\n` +
      `Tổng điểm: ${evaluationData.tongDiem}/100\n` +
      `Xếp loại: ${evaluationData.xepLoai}\n\n` +
      `Nhận xét chung: ${evaluationData.nhanXetChung}\n\n` +
      `Xem chi tiết tại hệ thống AI Chấm SKKN.`
    );
    window.location.href = `mailto:?subject=${subject}&body=${body}`;
  };

  const handleCopyLink = () => {
    const url = window.location.href;
    navigator.clipboard.writeText(url).then(() => {
      setIsCopied(true);
      setTimeout(() => setIsCopied(false), 2000);
    });
  };

  const handleCopySummary = () => {
    if (!evaluationData) return;
    const summary = 
      `KẾT QUẢ ĐÁNH GIÁ SÁNG KIẾN KINH NGHIỆM\n` +
      `------------------------------------\n` +
      `Tên: ${evaluationData.tenSangKien}\n` +
      `Tác giả: ${evaluationData.tenTacGia}\n` +
      `Điểm: ${evaluationData.tongDiem}/100\n` +
      `Xếp loại: ${evaluationData.xepLoai}\n` +
      `Nhận xét: ${evaluationData.nhanXetChung}`;
    
    navigator.clipboard.writeText(summary).then(() => {
      setIsCopied(true);
      setTimeout(() => setIsCopied(false), 2000);
    });
  };

  // Hàm hiển thị kết quả sử dụng ReactMarkdown với Accordion
  const formatResult = (text: string) => {
    if (!text) return null;

    // Tách văn bản thành các phần dựa trên tiêu đề PHẦN X
    const sections = text.split(/PHẦN (\d+)\. (.*?)(?:\n|$)/);
    const parsedSections: { id: string; title: string; content: string }[] = [];

    for (let i = 1; i < sections.length; i += 3) {
      parsedSections.push({
        id: sections[i],
        title: sections[i + 1],
        content: sections[i + 2]
      });
    }

    // Nếu không tách được theo PHẦN (văn phong cũ), hiển thị mặc định
    if (parsedSections.length === 0) {
      return (
        <div className="text-gray-800 leading-relaxed font-roboto prose prose-red max-w-none">
          <ReactMarkdown remarkPlugins={[remarkGfm]}>
            {text.replace(/={10,}/g, '---')}
          </ReactMarkdown>
        </div>
      );
    }

    return (
      <div className="space-y-4">
        {parsedSections.map((section) => (
          <AccordionItem 
            key={section.id} 
            title={`PHẦN ${section.id}. ${section.title}`}
            icon={
              section.id === '1' ? <FileSearch className="w-5 h-5 text-blue-600" /> :
              section.id === '2' ? <Target className="w-5 h-5 text-red-600" /> :
              section.id === '3' ? <Award className="w-5 h-5 text-yellow-600" /> :
              <Zap className="w-5 h-5 text-purple-600" />
            }
          >
            <div className="prose prose-red max-w-none text-justify">
              <ReactMarkdown remarkPlugins={[remarkGfm]}>
                {section.content.trim()}
              </ReactMarkdown>
            </div>
          </AccordionItem>
        ))}
      </div>
    );
  };

  const AccordionItem = ({ title, children, icon }: { title: string; children: React.ReactNode; icon?: React.ReactNode }) => {
    const [isOpen, setIsOpen] = useState(true);
    return (
      <div className="border border-gray-200 rounded-lg overflow-hidden bg-white shadow-sm transition-all hover:border-red-200">
        <button 
          onClick={() => setIsOpen(!isOpen)}
          className="w-full flex items-center justify-between p-4 bg-gray-50 hover:bg-red-50 transition-colors text-left"
        >
          <div className="flex items-center gap-3">
            {icon}
            <span className="font-bold text-gray-800">{title}</span>
          </div>
          {isOpen ? <ChevronUp className="w-5 h-5 text-gray-400" /> : <ChevronDown className="w-5 h-5 text-gray-400" />}
        </button>
        <AnimatePresence>
          {isOpen && (
            <motion.div 
              initial={{ height: 0, opacity: 0 }}
              animate={{ height: "auto", opacity: 1 }}
              exit={{ height: 0, opacity: 0 }}
              transition={{ duration: 0.3 }}
            >
              <div className="p-5 border-t border-gray-100">
                {children}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </div>
    );
  };

  // Hàm chuyển đổi Markdown sang HTML tĩnh để nhúng vào file Word
  const formatResultForDoc = (text: string) => {
    if (!text) return '';
    
    let html = text
      .replace(/={10,}/g, '<hr style="border-bottom: 2px solid #b91c1c; margin: 20px 0;" />')
      .replace(/PHẦN (\d+)\. (.*?)(?:\n|$)/g, '<h2 style="color: #b91c1c; margin-top: 24px; font-size: 16pt; font-family: Arial, sans-serif;">PHẦN $1. $2</h2>')
      .replace(/### (.*?)(?:\n|$)/g, '<h3 style="color: #dc2626; margin-top: 16px; font-size: 14pt; font-family: Arial, sans-serif;">$1</h3>')
      .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
      .replace(/\*([^*]+)\*/g, '<em>$1</em>');

    // Xử lý bảng Markdown đơn giản (nếu có)
    const lines = html.split('\n');
    let inTable = false;
    let tableHtml = '';
    const processedLines = [];

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();
      if (line.startsWith('|') && line.endsWith('|')) {
        if (!inTable) {
          inTable = true;
          tableHtml = '<table style="width:100%; border-collapse:collapse; margin:10pt 0;">';
        }
        
        // Bỏ qua dòng phân cách |---|---|
        if (line.includes('---')) continue;

        const cells = line.split('|').filter(c => c.trim() !== '' || line.indexOf(c) > 0 && line.indexOf(c) < line.length - 1);
        tableHtml += '<tr>';
        cells.forEach(cell => {
          const tag = i === 0 || (i > 0 && lines[i-1].includes('---')) ? 'th' : 'td';
          const style = tag === 'th' ? 'background-color:#f3f4f6; font-weight:bold; border:1pt solid #000; padding:5pt;' : 'border:1pt solid #000; padding:5pt;';
          tableHtml += `<${tag} style="${style}">${cell.trim()}</${tag}>`;
        });
        tableHtml += '</tr>';
      } else {
        if (inTable) {
          inTable = false;
          tableHtml += '</table>';
          processedLines.push(tableHtml);
          tableHtml = '';
        }
        processedLines.push(line);
      }
    }
    if (inTable) {
      tableHtml += '</table>';
      processedLines.push(tableHtml);
    }

    return processedLines.join('\n')
      .replace(/\n\s*-\s/g, '<br/>• ')
      .replace(/\n\s*\+\s/g, '<br/>&nbsp;&nbsp;&nbsp;&nbsp;◦ ')
      .replace(/\n/g, '<br/>');
  };

  // Hàm tạo và tải file Word
  const handleDownloadWord = () => {
    if (!evaluationData) return;

    // Xử lý tạo tên file an toàn bao gồm tên tác giả
    const safeAuthorName = evaluationData.tenTacGia 
      ? evaluationData.tenTacGia.replace(/[\\/:*?"<>|]/g, '').trim().replace(/\s+/g, '_')
      : 'TacGia_KhongRo';
    const fileName = `Phieu_Cham_SKKN_${safeAuthorName}.doc`;

    const header = `
      <html xmlns:o='urn:schemas-microsoft-com:office:office' 
            xmlns:w='urn:schemas-microsoft-com:office:word' 
            xmlns='http://www.w3.org/TR/REC-html40'>
      <head>
        <meta charset='utf-8'>
        <title>Phiếu Chấm Điểm</title>
        <!--[if gte mso 9]>
        <xml>
          <w:WordDocument>
            <w:View>Print</w:View>
            <w:Zoom>100</w:Zoom>
            <w:DoNotOptimizeForBrowser/>
          </w:WordDocument>
        </xml>
        <![endif]-->
        <style>
          @page {
            size: A4;
            margin: 2cm;
          }
          body {
            font-family: 'Times New Roman', serif;
            line-height: 1.5;
            color: #000;
            mso-line-height-rule: exactly;
          }
          p {
            margin-top: 0pt;
            margin-bottom: 10pt;
          }
          h1, h2, h3 {
            font-family: 'Arial', sans-serif;
            margin-top: 12pt;
            margin-bottom: 6pt;
            mso-line-height-rule: exactly;
          }
          table {
            border-collapse: collapse;
            width: 100%;
            mso-table-lspace: 0pt;
            mso-table-rspace: 0pt;
          }
          th, td {
            border: 1pt solid #000;
            padding: 8pt;
            vertical-align: top;
          }
          .no-border, .no-border td {
            border: none !important;
          }
          .text-center { text-align: center; }
          .text-right { text-align: right; }
          .bold { font-weight: bold; }
          .italic { font-style: italic; }
          .red { color: #b91c1c; }
          .bg-gray { background-color: #f3f4f6; }
          .summary-box {
            border: 1.5pt solid #d1d5db;
            padding: 12pt;
            background-color: #f9fafb;
            margin-bottom: 15pt;
          }
        </style>
      </head>
      <body>
    `;

    const footer = "</body></html>";

    let sourceHTML = "";

    if (docTemplate === 'modern') {
      sourceHTML = `
        <div style="max-width: 800px; margin: auto;">
            <h1 style="text-align: center; color: #b91c1c; font-size: 20pt; border-bottom: 2pt solid #b91c1c; padding-bottom: 10pt;">BÁO CÁO THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM</h1>
            <div style="margin-top: 20pt; margin-bottom: 20pt;">
              <p style="font-size: 14pt;"><span class="bold">Tên Sáng Kiến:</span> <span style="color: #1e40af;">${evaluationData.tenSangKien}</span></p>
              <p style="font-size: 14pt;"><span class="bold">Tác giả:</span> ${evaluationData.tenTacGia}</p>
            </div>
            
            <table style="margin-bottom: 25pt;">
                <tr class="bg-gray">
                    <th style="width: 25%;" class="text-center">Tổng điểm</th>
                    <th style="width: 25%;" class="text-center">Xếp loại</th>
                    <th style="width: 25%;" class="text-center">Trùng lặp</th>
                    <th style="width: 25%;" class="text-center">Nguy cơ</th>
                </tr>
                <tr>
                    <td class="text-center bold red" style="font-size: 18pt;">${evaluationData.tongDiem}/100</td>
                    <td class="text-center bold" style="font-size: 14pt;">${evaluationData.xepLoai}</td>
                    <td class="text-center bold">${evaluationData.tyLeTrungLap}</td>
                    <td class="text-center bold">${evaluationData.nguyCoDaoVan}</td>
                </tr>
            </table>

            <div class="summary-box">
              <p class="bold" style="margin-top: 0;">NHẬN XÉT CHUNG CỦA HỘI ĐỒNG:</p>
              <p class="italic">"${evaluationData.nhanXetChung}"</p>
            </div>

            <div style="margin-top: 20pt;">
              ${formatResultForDoc(evaluationData.chiTietDanhGia)}
            </div>

            <table class="no-border" style="margin-top: 50pt; width: 100%;">
                <tr>
                    <td style="width: 50%;"></td>
                    <td style="width: 50%; text-align: center;">
                        <p class="italic">Ngày ..... tháng ..... năm 20...</p>
                        <p class="bold">GIÁM KHẢO THẨM ĐỊNH</p>
                        <p style="margin-top: 60pt;" class="bold">(Ký và ghi rõ họ tên)</p>
                        <p style="font-size: 10pt; color: #6b7280; margin-top: 5pt;">Hệ thống hỗ trợ bởi AI</p>
                    </td>
                </tr>
            </table>
        </div>
      `;
    } else if (docTemplate === 'formal') {
      sourceHTML = `
        <div style="font-family: 'Times New Roman', serif;">
            <table class="no-border" style="width: 100%; margin-bottom: 20pt;">
              <tr>
                <td style="width: 40%; text-align: center;">
                  <p class="bold" style="font-size: 12pt; margin: 0;">SỞ GIÁO DỤC VÀ ĐÀO TẠO</p>
                  <p class="bold" style="font-size: 12pt; margin: 0; border-bottom: 1pt solid black; display: inline-block; padding-bottom: 2pt;">HỘI ĐỒNG THẨM ĐỊNH</p>
                </td>
                <td style="width: 60%; text-align: center;">
                  <p class="bold" style="font-size: 12pt; margin: 0;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</p>
                  <p class="bold" style="font-size: 12pt; margin: 0;">Độc lập - Tự do - Hạnh phúc</p>
                  <p style="margin: 0;">-----------------------</p>
                </td>
              </tr>
            </table>

            <h1 style="text-align: center; font-size: 16pt; margin-top: 30pt; margin-bottom: 30pt;">PHIẾU ĐÁNH GIÁ, XẾP LOẠI SÁNG KIẾN KINH NGHIỆM</h1>
            
            <p style="font-size: 14pt; margin-bottom: 10pt;">1. Họ và tên tác giả: ${evaluationData.tenTacGia}</p>
            <p style="font-size: 14pt; margin-bottom: 10pt;">2. Tên sáng kiến: <span class="bold">${evaluationData.tenSangKien}</span></p>
            
            <p style="font-size: 14pt; margin-top: 20pt;" class="bold">KẾT QUẢ ĐÁNH GIÁ:</p>
            <table style="width: 100%; margin-top: 10pt;">
              <tr>
                <td style="width: 50%;" class="bold bg-gray">Tổng số điểm:</td>
                <td style="width: 50%;" class="text-center bold">${evaluationData.tongDiem} / 100 điểm</td>
              </tr>
              <tr>
                <td class="bold bg-gray">Xếp loại:</td>
                <td class="text-center bold">${evaluationData.xepLoai}</td>
              </tr>
              <tr>
                <td class="bold bg-gray">Tỷ lệ trùng lặp:</td>
                <td class="text-center">${evaluationData.tyLeTrungLap}</td>
              </tr>
            </table>

            <p style="font-size: 14pt; margin-top: 20pt;" class="bold">NHẬN XÉT CHI TIẾT:</p>
            <div style="border: 1pt solid black; padding: 10pt; min-height: 100pt;">
              ${formatResultForDoc(evaluationData.chiTietDanhGia)}
            </div>

            <table class="no-border" style="margin-top: 40pt; width: 100%;">
              <tr>
                <td style="width: 50%; text-align: center;">
                  <p class="bold">NGƯỜI VIẾT SÁNG KIẾN</p>
                  <p class="italic">(Ký tên)</p>
                  <br/><br/><br/><br/>
                  <p class="bold">${evaluationData.tenTacGia}</p>
                </td>
                <td style="width: 50%; text-align: center;">
                  <p class="italic">Ngày ..... tháng ..... năm 20...</p>
                  <p class="bold">GIÁM KHẢO CHẤM ĐIỂM</p>
                  <p class="italic">(Ký, ghi rõ họ tên)</p>
                  <br/><br/><br/><br/>
                  <p class="bold">..........................................</p>
                </td>
              </tr>
            </table>
        </div>
      `;
    } else {
      // Standard template
      sourceHTML = `
        <div style="font-family: 'Times New Roman', serif; font-size: 14pt;">
            <h1 style="text-align: center; color: #b91c1c; font-size: 18pt; margin-bottom: 20pt;">PHIẾU ĐÁNH GIÁ SÁNG KIẾN KINH NGHIỆM</h1>
            <p><span class="bold">Tên Sáng Kiến:</span> ${evaluationData.tenSangKien}</p>
            <p><span class="bold">Tác giả:</span> ${evaluationData.tenTacGia}</p>
            
            <table style="margin-top: 15pt; margin-bottom: 20pt;">
                <tr class="bg-gray">
                    <th class="text-center">Tổng điểm</th>
                    <th class="text-center">Xếp loại</th>
                    <th class="text-center">Trùng lặp</th>
                    <th class="text-center">Nguy cơ bị loại</th>
                </tr>
                <tr>
                    <td class="text-center bold red">${evaluationData.tongDiem}/100</td>
                    <td class="text-center bold">${evaluationData.xepLoai}</td>
                    <td class="text-center">${evaluationData.tyLeTrungLap}</td>
                    <td class="text-center">${evaluationData.nguyCoDaoVan}</td>
                </tr>
            </table>

            <div style="border-left: 4pt solid #d1d5db; padding-left: 10pt; margin-bottom: 20pt;">
              <p><span class="bold">Nhận xét chung:</span> <span class="italic">${evaluationData.nhanXetChung}</span></p>
            </div>

            <div style="margin-top: 10pt;">
              ${formatResultForDoc(evaluationData.chiTietDanhGia)}
            </div>

            <table class="no-border" style="width: 100%; margin-top: 40pt;">
                <tr>
                    <td style="width: 50%;"></td>
                    <td style="width: 50%; text-align: center;">
                        <p class="italic">Ngày ..... tháng ..... năm 20...</p>
                        <p class="bold">GIÁM KHẢO THẨM ĐỊNH</p>
                        <br/><br/><br/><br/>
                        <p class="bold">(Hệ thống AI)</p>
                    </td>
                </tr>
            </table>
        </div>
      `;
    }

    const source = header + sourceHTML + footer;
    const blob = new Blob(['\ufeff', source], { type: 'application/msword' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  return (
    <div className="min-h-screen bg-gray-50 font-roboto" style={{ fontFamily: "'Roboto', sans-serif" }}>
      {/* Header - Ẩn khi in */}
      <header className="bg-gradient-to-r from-red-800 to-red-600 text-white shadow-lg print:hidden">
        <div className="max-w-7xl mx-auto px-4 py-6 sm:px-6 lg:px-8 flex items-center gap-4">
          <div className="bg-yellow-400 p-3 rounded-full shadow-inner">
            <UserCheck className="w-8 h-8 text-red-900" />
          </div>
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-yellow-50 uppercase drop-shadow-md">Hệ Thống AI Chấm Sáng Kiến Kinh Nghiệm</h1>
          </div>
        </div>
      </header>

      {/* Main Container - Tối ưu khi in */}
      <main className="max-w-7xl mx-auto px-4 py-8 sm:px-6 lg:px-8 print:p-0 print:m-0">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8 print:block">
          
          {/* Left Column: Input Form - Ẩn khi in */}
          <div className="lg:col-span-5 space-y-6 print:hidden">
            <div className="bg-white rounded-xl shadow-md border border-gray-200 overflow-hidden flex flex-col h-full p-6">
              <div className="space-y-5">
                <div className="flex justify-between items-center">
                  <h3 className="text-sm font-bold text-gray-700 uppercase tracking-wider">Thông tin sáng kiến</h3>
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Cấp học</label>
                  <select 
                    value={level}
                    onChange={(e) => setLevel(e.target.value)}
                    className="w-full rounded-md border-gray-300 shadow-sm focus:border-red-500 focus:ring-red-500 bg-white border p-2.5 text-gray-700"
                  >
                    <option value="Mầm non">Mầm non</option>
                    <option value="Tiểu học">Tiểu học</option>
                    <option value="THCS">Trung học Cơ sở (THCS)</option>
                    <option value="THPT">Trung học Phổ thông (THPT)</option>
                    <option value="GDTX">Giáo dục Thường xuyên</option>
                  </select>
                </div>

                <div>
                  <div className="flex justify-between items-center mb-1">
                    <label className="block text-sm font-medium text-gray-700">Nội dung tóm tắt / Toàn văn</label>
                    <input 
                      type="file" 
                      ref={fileInputRef}
                      onChange={handleFileUpload}
                      accept=".txt,.docx,.pdf"
                      className="hidden"
                    />
                    <button 
                      onClick={() => fileInputRef.current?.click()}
                      disabled={isFileReading || isLoading}
                      type="button"
                      className="text-xs flex items-center gap-1.5 text-blue-700 hover:text-blue-900 font-medium bg-blue-50 px-3 py-1.5 rounded border border-blue-200 transition-colors disabled:opacity-50"
                    >
                      {isFileReading ? <RefreshCw className="w-3.5 h-3.5 animate-spin" /> : <UploadCloud className="w-3.5 h-3.5" />}
                      {isFileReading ? 'Đang trích xuất...' : 'Tải file lên (.txt, .docx, .pdf)'}
                    </button>
                  </div>
                  
                  <textarea 
                    value={content}
                    onChange={(e) => setContent(e.target.value)}
                    rows={12}
                    disabled={isFileReading}
                    placeholder="Dán toàn bộ nội dung sáng kiến kinh nghiệm vào đây hoặc nhấn tải file lên..."
                    className="w-full rounded-md border-gray-300 shadow-sm focus:border-red-500 focus:ring-red-500 border p-3 text-gray-700 text-sm leading-relaxed disabled:bg-gray-50"
                  />
                </div>

                {error && (
                  <div className="p-3 bg-red-50 text-red-700 rounded-md text-sm border border-red-200 flex gap-2 items-start">
                    <ShieldAlert className="w-5 h-5 flex-shrink-0" />
                    {error}
                  </div>
                )}

                <button 
                  onClick={handleEvaluate}
                  disabled={isLoading || isFileReading}
                  className={`w-full flex items-center justify-center gap-2 py-3 px-4 border border-transparent rounded-md shadow-sm text-base font-medium text-white transition-all
                    ${(isLoading || isFileReading)
                      ? 'bg-red-400 cursor-not-allowed' 
                      : 'bg-red-700 hover:bg-red-800 hover:shadow-lg focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-red-500'}`}
                >
                  {isLoading ? (
                    <>
                      <RefreshCw className="w-5 h-5 animate-spin" />
                      Giám khảo đang phân tích...
                    </>
                  ) : (
                    <>
                      <FileSearch className="w-5 h-5" />
                      Tiến hành Chấm điểm & Đánh giá
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>

          {/* Right Column: Output/Results - Tối ưu hiển thị cho PDF/Print */}
          <div className="lg:col-span-7 print:w-full print:block">
            <div className="bg-white rounded-xl shadow-md border border-gray-200 h-full flex flex-col print:shadow-none print:border-none print:m-0 print:p-0">
              
              {/* Tiêu đề Kết quả và Các nút hành động */}
              <div className="bg-yellow-50 px-6 py-4 border-b border-yellow-200 flex justify-between items-center rounded-t-xl print:hidden">
                <h2 className="text-lg font-bold text-yellow-800 flex items-center gap-2">
                  <Star className="w-5 h-5 text-yellow-600 fill-current" />
                  Kết Quả Thẩm Định Của Hội Đồng
                </h2>
                
                {/* Nút In ấn và Tải Word (Chỉ hiện khi có kết quả) */}
                {evaluationData && !isLoading && (
                  <div className="flex items-center gap-2">
                    <div className="hidden md:flex items-center gap-2 mr-2 bg-white/50 p-1 rounded border border-yellow-200">
                      <span className="text-[10px] font-bold text-yellow-800 uppercase px-1">Mẫu Word:</span>
                      <select 
                        value={docTemplate}
                        onChange={(e) => setDocTemplate(e.target.value as any)}
                        className="text-xs bg-transparent border-none focus:ring-0 font-medium text-yellow-900 cursor-pointer"
                      >
                        <option value="standard">Tiêu chuẩn</option>
                        <option value="modern">Hiện đại</option>
                        <option value="formal">Trang trọng</option>
                      </select>
                    </div>
                    <button 
                      onClick={() => window.print()}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-white border border-gray-300 rounded text-sm font-medium text-gray-700 hover:bg-gray-50 transition-colors shadow-sm"
                    >
                      <Printer className="w-4 h-4" /> <span className="hidden sm:inline">In PDF</span>
                    </button>
                    <button 
                      onClick={() => setShowShareModal(true)}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-white border border-gray-300 rounded text-sm font-medium text-gray-700 hover:bg-gray-50 transition-colors shadow-sm"
                    >
                      <Share2 className="w-4 h-4" /> <span className="hidden sm:inline">Chia sẻ</span>
                    </button>
                    <button 
                      onClick={handleDownloadWord}
                      className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 border border-transparent rounded text-sm font-medium text-white hover:bg-blue-700 transition-colors shadow-sm"
                    >
                      <Download className="w-4 h-4" /> <span className="hidden sm:inline">Tải Word</span>
                    </button>
                  </div>
                )}
              </div>
              
              <div className="p-8 flex-1 overflow-auto bg-[url('https://www.transparenttextures.com/patterns/cream-paper.png')] bg-repeat flex flex-col gap-8 print:p-0 print:bg-none print:block print:overflow-visible">
                {!evaluationData && !isLoading && (
                  <div className="h-full flex flex-col items-center justify-center text-gray-400 opacity-60 m-auto print:hidden">
                    <BookOpen className="w-24 h-24 mb-4 text-gray-300" />
                    <p className="text-lg text-center">Bảng đánh giá sẽ xuất hiện tại đây<br/>sau khi bạn gửi hồ sơ sáng kiến.</p>
                  </div>
                )}

                {isLoading && (
                  <div className="h-full flex flex-col items-center justify-center text-red-600 m-auto print:hidden">
                    <div className="animate-pulse flex flex-col items-center">
                      <FileSearch className="w-16 h-16 mb-4" />
                      <p className="text-lg font-medium">Đang quét đạo văn & phân tích chuyên môn...</p>
                      <p className="text-sm text-gray-500 mt-2">Việc này có thể mất vài giây. Vui lòng chờ.</p>
                    </div>
                  </div>
                )}

                {evaluationData && !isLoading && (
                  <>
                    {/* Mục Bảng Tổng Hợp */}
                    <motion.div 
                      initial={{ opacity: 0, y: 20 }}
                      animate={{ opacity: 1, y: 0 }}
                      className="bg-white p-6 rounded-xl border-2 border-red-100 shadow-sm relative overflow-hidden print:border print:shadow-none print:break-inside-avoid"
                    >
                      <div className="absolute top-0 right-0 bg-red-600 text-white text-xs font-bold px-3 py-1 rounded-bl-lg print:border print:border-red-600 print:text-red-700 print:bg-white">BẢNG TÓM TẮT</div>
                      <h3 className="text-lg font-bold text-red-800 mb-4 pb-2 flex items-center gap-2">
                        <BarChart className="w-6 h-6 text-red-600" />
                        Tổng Hợp Kết Quả Đánh Giá
                      </h3>

                      <div className="mb-6 pb-5 border-b border-gray-100">
                        <h4 className="text-xs uppercase tracking-wider text-gray-500 font-bold mb-1">Tên Sáng Kiến Kinh Nghiệm:</h4>
                        <p className="text-base font-bold text-blue-900 leading-snug mb-3">{evaluationData.tenSangKien}</p>
                        <h4 className="text-xs uppercase tracking-wider text-gray-500 font-bold mb-1">Tác Giả:</h4>
                        <p className="text-sm font-semibold text-gray-800">{evaluationData.tenTacGia}</p>
                      </div>
                      
                      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
                        <div className="bg-red-50 rounded-lg p-4 flex flex-col items-center justify-center text-center border border-red-100 shadow-sm print:bg-white print:border-gray-300 relative group">
                          <span className="text-sm text-gray-600 font-medium mb-2">Tổng điểm</span>
                          <div className="flex items-baseline gap-1">
                            <span className="text-4xl font-black text-red-700">{evaluationData.tongDiem}</span>
                            <span className="text-sm text-gray-500 font-bold">/100</span>
                          </div>
                          <div className="w-full bg-gray-200 h-1.5 rounded-full mt-3 overflow-hidden">
                            <motion.div 
                              initial={{ width: 0 }}
                              animate={{ width: `${evaluationData.tongDiem}%` }}
                              className="h-full bg-red-600"
                            />
                          </div>
                        </div>
                        
                        <div className="bg-yellow-50 rounded-lg p-4 flex flex-col items-center justify-center text-center border border-yellow-100 shadow-sm print:bg-white print:border-gray-300">
                          <span className="text-sm text-gray-600 font-medium mb-1">Xếp loại</span>
                          <Award className={`w-8 h-8 mb-1 ${['Xuất sắc', 'Tốt'].includes(evaluationData.xepLoai) ? 'text-yellow-600' : 'text-gray-400'}`} />
                          <span className="text-lg font-bold text-gray-800 uppercase leading-tight">{evaluationData.xepLoai}</span>
                        </div>

                        <div className="bg-blue-50 rounded-lg p-4 flex flex-col items-center justify-center text-center border border-blue-100 shadow-sm print:bg-white print:border-gray-300">
                          <span className="text-sm text-gray-600 font-medium mb-1">Trùng lặp</span>
                          <PieChart className="w-8 h-8 mb-1 text-blue-600" />
                          <span className="text-lg font-bold text-gray-800">{evaluationData.tyLeTrungLap}</span>
                          <div className="w-full bg-gray-200 h-1.5 rounded-full mt-3 overflow-hidden">
                            <motion.div 
                              initial={{ width: 0 }}
                              animate={{ width: evaluationData.tyLeTrungLap }}
                              className="h-full bg-blue-600"
                            />
                          </div>
                        </div>

                        <div className={`rounded-lg p-4 flex flex-col items-center justify-center text-center border shadow-sm print:bg-white print:border-gray-300 ${evaluationData.nguyCoDaoVan === 'Thấp' ? 'bg-green-50 border-green-100 text-green-700' : evaluationData.nguyCoDaoVan === 'Trung bình' ? 'bg-orange-50 border-orange-100 text-orange-700' : 'bg-red-100 border-red-200 text-red-700'}`}>
                          <span className="text-sm font-medium mb-1 opacity-90">Nguy cơ bị loại</span>
                          <ShieldAlert className="w-8 h-8 mb-1" />
                          <span className="text-lg font-bold uppercase">{evaluationData.nguyCoDaoVan}</span>
                        </div>
                      </div>

                      <div className="bg-gray-50 p-4 rounded-lg border border-gray-200 text-gray-700 text-sm italic relative print:bg-white">
                        <span className="absolute -top-3 left-4 bg-gray-50 px-2 text-xs font-bold text-gray-500 uppercase tracking-wider print:bg-white">Nhận xét chung của Giám khảo</span>
                        <div className="flex gap-2">
                          <Info className="w-4 h-4 text-gray-400 flex-shrink-0 mt-0.5" />
                          <p>"{evaluationData.nhanXetChung}"</p>
                        </div>
                      </div>
                    </motion.div>

                    {/* Chi tiết đánh giá */}
                    <motion.div 
                      initial={{ opacity: 0, y: 20 }}
                      animate={{ opacity: 1, y: 0 }}
                      transition={{ delay: 0.2 }}
                      className="bg-white p-6 rounded-xl border border-gray-200 shadow-sm print:border-none print:shadow-none print:p-0"
                    >
                      <div className="flex justify-between items-center mb-6 border-b border-gray-200 pb-2">
                        <h3 className="text-lg font-bold text-gray-800 flex items-center gap-2">
                          <FileText className="w-5 h-5 text-gray-500" />
                          Báo Cáo Thẩm Định Chi Tiết
                        </h3>
                        <div className="border-4 border-red-700 text-red-700 p-2 transform rotate-12 opacity-80 rounded-sm print:hidden">
                          <div className="border border-red-700 p-1 text-center font-bold tracking-widest uppercase text-xs">
                            ĐÃ THẨM ĐỊNH<br/>
                            <span className="text-[10px]">HỘI ĐỒNG AI</span>
                          </div>
                        </div>
                      </div>
                      
                      {formatResult(evaluationData.chiTietDanhGia)}
                    </motion.div>

                    {/* Model Indicator */}
                    <div className="flex items-center justify-center gap-2 mt-2 pb-4 text-[10px] text-gray-400 font-medium uppercase tracking-widest print:hidden">
                      <Zap className="w-3 h-3 text-purple-400" />
                      <span>Powered by Gemini 3 Flash</span>
                    </div>
                  </>
                )}
              </div>
            </div>
          </div>

        </div>
      </main>

      {/* Modal Chia sẻ */}
      <AnimatePresence>
        {showShareModal && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/50 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white rounded-2xl shadow-2xl w-full max-w-md overflow-hidden"
            >
              <div className="p-6 border-b border-gray-100 flex justify-between items-center bg-gray-50">
                <h3 className="text-xl font-bold text-gray-800 flex items-center gap-2">
                  <Share2 className="w-5 h-5 text-blue-600" />
                  Chia sẻ kết quả
                </h3>
                <button 
                  onClick={() => setShowShareModal(false)}
                  className="p-2 hover:bg-gray-200 rounded-full transition-colors"
                >
                  <X className="w-5 h-5 text-gray-500" />
                </button>
              </div>
              
              <div className="p-6 space-y-4">
                <p className="text-sm text-gray-600 mb-4">
                  Chọn phương thức bạn muốn chia sẻ báo cáo thẩm định này:
                </p>
                
                <button 
                  onClick={handleShareEmail}
                  className="w-full flex items-center gap-4 p-4 rounded-xl border border-gray-200 hover:border-blue-300 hover:bg-blue-50 transition-all group"
                >
                  <div className="bg-blue-100 p-3 rounded-full group-hover:bg-blue-200 transition-colors">
                    <Mail className="w-6 h-6 text-blue-600" />
                  </div>
                  <div className="text-left">
                    <div className="font-bold text-gray-800">Gửi qua Email</div>
                    <div className="text-xs text-gray-500">Gửi tóm tắt kết quả trực tiếp cho đồng nghiệp</div>
                  </div>
                </button>

                <button 
                  onClick={handleCopySummary}
                  className="w-full flex items-center gap-4 p-4 rounded-xl border border-gray-200 hover:border-emerald-300 hover:bg-emerald-50 transition-all group"
                >
                  <div className="bg-emerald-100 p-3 rounded-full group-hover:bg-emerald-200 transition-colors">
                    {isCopied ? <Check className="w-6 h-6 text-emerald-600" /> : <Copy className="w-6 h-6 text-emerald-600" />}
                  </div>
                  <div className="text-left">
                    <div className="font-bold text-gray-800">Sao chép tóm tắt</div>
                    <div className="text-xs text-gray-500">Copy nội dung tóm tắt để dán vào Zalo/Messenger</div>
                  </div>
                </button>

                <button 
                  onClick={handleCopyLink}
                  className="w-full flex items-center gap-4 p-4 rounded-xl border border-gray-200 hover:border-purple-300 hover:bg-purple-50 transition-all group"
                >
                  <div className="bg-purple-100 p-3 rounded-full group-hover:bg-purple-200 transition-colors">
                    <Link className="w-6 h-6 text-purple-600" />
                  </div>
                  <div className="text-left">
                    <div className="font-bold text-gray-800">Sao chép liên kết ứng dụng</div>
                    <div className="text-xs text-gray-500">Chia sẻ địa chỉ website cho người khác</div>
                  </div>
                </button>
              </div>
              
              <div className="p-4 bg-gray-50 border-t border-gray-100 text-center">
                <button 
                  onClick={() => setShowShareModal(false)}
                  className="text-sm font-bold text-gray-500 hover:text-gray-700"
                >
                  Đóng
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
};

export default App;
