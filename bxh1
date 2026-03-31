<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <meta name="referrer" content="no-referrer">
    <title>Dashboard Phân Tích FastMoss - Trợ Lý AI & Cloud</title>
    
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    
    <script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    
    <style>
        body { font-family: 'Inter', sans-serif; background-color: #f3f4f6; margin: 0; padding: 25px; color: #111827; }
        .container { max-width: 1550px; margin: auto; box-sizing: border-box; }
        .header { text-align: center; margin-bottom: 25px; position: relative; }
        .header h2 { margin: 0; font-size: 26px; font-weight: 700; color: #1f2937; }
        .header .main-desc { margin: 5px 0 0 0; color: #6b7280; font-size: 14px; }
        .header .file-desc { margin: 12px 0 0 0; color: #10b981; font-size: 14px; font-weight: 600; display: none; text-transform: uppercase; background: #ecfdf5; padding: 8px 15px; border-radius: 8px; border: 1px solid #a7f3d0; width: fit-content; margin-left: auto; margin-right: auto;}
        
        .cloud-badge { display: inline-block; background: #e0f2fe; color: #1e40af; padding: 6px 14px; border-radius: 20px; font-size: 12px; font-weight: bold; margin-top: 12px; border: 1px solid #bfdbfe; }
        
        .sync-box { padding: 25px; background: white; border-radius: 12px; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); margin-bottom: 25px; border: 1px solid #e5e7eb; width: 65%; margin-left: auto; margin-right: auto;}
        .upload-primary { background: #f8fafc; border: 2px dashed #3b82f6; border-radius: 12px; padding: 30px; text-align: center; margin-bottom: 20px; transition: 0.3s; }
        .upload-primary:hover { background: #eff6ff; border-color: #2563eb; }
        .upload-secondary { border-top: 1px solid #e2e8f0; padding-top: 20px; text-align: center; }

        .input-group { display: flex; gap: 10px; justify-content: center; align-items: center; margin-bottom: 10px; }
        .input-box { padding: 10px 15px; border-radius: 8px; border: 1px solid #cbd5e1; width: 450px; font-family: 'Inter'; outline: none; font-size: 13px;}
        .action-btn { padding: 10px 20px; background: #3b82f6; color: white; border: none; border-radius: 8px; cursor: pointer; font-weight: bold; font-size: 13px; transition: 0.2s;}
        .action-btn:hover { background: #2563eb; }
        .sync-btn { background: #10b981; } .sync-btn:hover { background: #059669; }
        .ai-btn { background: linear-gradient(135deg, #8b5cf6, #3b82f6); color: white; border: none; padding: 8px 16px; border-radius: 8px; cursor: pointer; font-weight: 600; transition: all 0.3s; font-size: 13px;}
        .ai-btn:disabled { opacity: 0.7; cursor: not-allowed; }
        
        .section-controls { display: flex; justify-content: space-between; margin-bottom: 15px; flex-wrap: wrap; gap: 10px;}
        .controls-right { display: flex; gap: 10px; }
        .toggle-btn { padding: 8px 16px; background: white; border: 1px solid #d1d5db; border-radius: 8px; cursor: pointer; font-size: 13px; font-weight: 600; color: #374151; transition: 0.2s; }
        .toggle-btn:hover { background: #f8fafc; color: #3b82f6; border-color: #3b82f6; }
        
        .hidden-charts { display: none !important; }
        .ai-insight-box { background: linear-gradient(to right, #f8fafc, #eff6ff); border-left: 4px solid #8b5cf6; border-radius: 12px; padding: 20px; margin-bottom: 25px; display: none; line-height: 1.6; font-size: 14px; }
        
        .kpi-container { display: flex; gap: 20px; margin-bottom: 25px; }
        .kpi-card { flex: 1; background: white; padding: 20px; border-radius: 12px; border: 1px solid #e5e7eb; position: relative; }
        .kpi-card::before { content: ''; position: absolute; top: 0; left: 0; width: 4px; height: 100%; }
        .kpi-card:nth-child(1)::before { background-color: #10b981; } .kpi-card:nth-child(2)::before { background-color: #3b82f6; } .kpi-card:nth-child(3)::before { background-color: #8b5cf6; } 
        .kpi-card h3 { margin: 0; color: #6b7280; font-size: 13px; text-transform: uppercase; }
        .kpi-card p { margin: 8px 0 0 0; font-size: 28px; font-weight: 700; color: #111827; }

        .charts-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 25px; }
        .chart-box { background: white; padding: 20px; border-radius: 12px; border: 1px solid #e5e7eb; height: 440px; display: flex; flex-direction: column; }
        .chart-header h3 { font-size: 16px; margin: 0 0 4px 0; }
        .chart-content { flex: 1; width: 100%; position: relative; }
        
        .master-table-container { background: white; padding: 25px; border-radius: 12px; border: 1px solid #e5e7eb; overflow-x: auto; margin-bottom: 30px;}
        .filter-section { display: flex; flex-wrap: wrap; gap: 15px; margin-bottom: 20px; background: #f8fafc; padding: 15px; border-radius: 8px; }
        .filter-group { display: flex; flex-direction: column; flex: 1; min-width: 140px; }
        .filter-group label { font-size: 13px; font-weight: 600; margin-bottom: 6px; }
        .filter-group select, .filter-group input { padding: 10px; border: 1px solid #d1d5db; border-radius: 6px; font-size: 13px; }
        
        .data-table { width: 100%; border-collapse: collapse; font-size: 13px; text-align: left; white-space: nowrap; }
        .data-table th, .data-table td { padding: 12px 8px; border-bottom: 1px solid #f3f4f6; }
        .data-table th { background-color: #f9fafb; font-weight: 600; position: sticky; top: 0; z-index: 10; cursor: pointer; }
        .sort-active { color: #3b82f6; }
        .sort-icon { margin-left: 3px; font-size: 10px; color: #9ca3af; display: inline-block; width: 10px;}
        .img-cell img { width: 60px; height: 60px; object-fit: cover; border-radius: 8px; }
        .product-name-cell { white-space: normal; min-width: 180px; max-width: 250px; line-height: 1.4; }
        .text-right { text-align: right; }
        
        .row-ai-btn { background: #f3f4f6; color: #6d28d9; border: 1px solid #ddd; padding: 6px 10px; border-radius: 6px; cursor: pointer; font-size: 12px; font-weight: 600; width: 100%; text-align: left; display: flex; justify-content: space-between; align-items: center;}
        .row-ai-btn:hover { background: #ede9fe; border-color: #8b5cf6; }
        .btn-seo { color: #0f766e; } .btn-seo:hover { background: #f0fdf4; border-color: #10b981; }
        .btn-live { color: #be123c; } .btn-live:hover { background: #fff1f2; border-color: #f43f5e; }
        .ai-btn-group { display: flex; flex-direction: column; gap: 5px; min-width: 110px; }

        .pagination-container { display: flex; justify-content: center; gap: 15px; margin-top: 25px; }
        
        #loadingStatus { display: none; text-align: center; color: #3b82f6; font-weight: 600; margin-top: 15px; font-size: 14px;}
        .msg-display { font-weight: 600; text-align: center; margin-top: 15px; display: none; padding: 12px; border-radius: 8px; font-size: 14px; }
        
        /* Modal Defaults */
        .modal-overlay { display: none; position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(0,0,0,0.5); z-index: 100; justify-content: center; align-items: center; }
        .modal-content { background: white; width: 90%; max-width: 650px; border-radius: 12px; padding: 25px; max-height: 85vh; display: flex; flex-direction: column; }
        .modal-header { border-bottom: 1px solid #e5e7eb; padding-bottom: 15px; margin-bottom: 15px; display: flex; justify-content: space-between; align-items: center;}
        .modal-body { overflow-y: auto; flex: 1 1 auto; max-height: 60vh; font-size: 14px; line-height: 1.6; color: #4b5563; white-space: pre-wrap; padding-right: 15px; }
        .modal-body::-webkit-scrollbar { width: 6px; }
        .modal-body::-webkit-scrollbar-track { background: #f8fafc; border-radius: 8px; }
        .modal-body::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 8px; }
        .modal-body::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
        .modal-close { background: none; border: none; font-size: 24px; cursor: pointer; color: #9ca3af; transition: 0.2s; }
        .modal-close:hover { color: #111827; }
        .ai-loading { display: inline-block; width: 16px; height: 16px; border: 2px solid rgba(139, 92, 246, 0.3); border-radius: 50%; border-top-color: #8b5cf6; animation: spin 1s ease-in-out infinite; margin-right: 8px; vertical-align: middle; }
        @keyframes spin { to { transform: rotate(360deg); } }

        /* --- FLOATING CHAT UI CSS --- */
        .chat-floating-btn { position: fixed; bottom: 30px; right: 30px; background: linear-gradient(135deg, #8b5cf6, #3b82f6); color: white; border: none; border-radius: 30px; padding: 12px 24px; font-weight: bold; font-family: 'Inter'; font-size: 14px; cursor: pointer; box-shadow: 0 4px 15px rgba(59, 130, 246, 0.4); z-index: 999; display: flex; align-items: center; gap: 8px; transition: transform 0.3s; }
        .chat-floating-btn:hover { transform: scale(1.05); }
        .chat-window { position: fixed; bottom: 85px; right: 30px; width: 360px; height: 500px; background: white; border-radius: 12px; box-shadow: 0 10px 25px rgba(0,0,0,0.15); border: 1px solid #e5e7eb; display: none; flex-direction: column; z-index: 1000; overflow: hidden; }
        .chat-header { background: linear-gradient(to right, #8b5cf6, #3b82f6); color: white; padding: 15px; font-weight: 600; display: flex; justify-content: space-between; align-items: center; font-size: 15px;}
        .chat-messages { flex: 1; padding: 15px; overflow-y: auto; display: flex; flex-direction: column; gap: 12px; background: #f8fafc; font-size: 13px;}
        .chat-msg { max-width: 85%; padding: 10px 14px; border-radius: 10px; line-height: 1.5; word-wrap: break-word; }
        .chat-msg.user { align-self: flex-end; background: #3b82f6; color: white; border-bottom-right-radius: 2px; }
        .chat-msg.ai { align-self: flex-start; background: white; color: #1f2937; border-bottom-left-radius: 2px; border: 1px solid #e2e8f0; box-shadow: 0 1px 2px rgba(0,0,0,0.05);}
        .chat-input-area { display: flex; padding: 12px; border-top: 1px solid #e2e8f0; background: white; gap: 8px;}
        .chat-input-area input { flex: 1; padding: 10px 12px; border: 1px solid #cbd5e1; border-radius: 8px; outline: none; font-family: 'Inter'; font-size: 13px;}
        .chat-input-area input:focus { border-color: #3b82f6; }
        .chat-input-area button { background: #3b82f6; color: white; border: none; padding: 10px 15px; border-radius: 8px; cursor: pointer; font-weight: bold; transition: 0.2s;}
        .chat-input-area button:hover { background: #2563eb; }

        /* --- PRINT / PDF EXPORT STYLES --- */
        @media print {
            @page { size: landscape; margin: 10mm; }
            body { background: white; padding: 0; color: black; }
            .container { max-width: 100%; width: 100%; }
            .sync-box, .section-controls, .filter-section, .pagination-container, .chat-floating-btn, .chat-window, .ai-insight-box, .cloud-badge { display: none !important; }
            .header h2 { color: black; }
            .kpi-container { gap: 10px; }
            .kpi-card { border: 1px solid #ccc; box-shadow: none; padding: 10px; }
            .chart-box { border: 1px solid #ccc; box-shadow: none; break-inside: avoid; }
            .master-table-container { box-shadow: none; border: none; padding: 0; overflow: visible; }
            .data-table { width: 100%; }
            .data-table th { position: static; background: #f3f4f6; color: black; border-bottom: 2px solid #ccc; }
            .data-table td { border-bottom: 1px solid #eee; }
            .data-table th:last-child, .data-table td:last-child { display: none !important; } /* Ẩn cột AI khi in PDF */
            a { text-decoration: none; color: black; }
        }
    </style>
</head>
<body>

<div class="container">
    <div class="header">
        <h2>Bảng Phân Tích Dữ Liệu TikTok Shop</h2>
        <p class="main-desc">Phân tích hiệu suất Doanh thu, Tăng trưởng, Hoa hồng và Tự động làm sạch dữ liệu</p>
        <div id="cloudSyncStatus" class="cloud-badge">☁️ Khởi tạo hệ thống...</div>
        <p class="file-desc" id="fileNameSubtitle"></p>
    </div>

    <!-- KHU VỰC NHẬP DỮ LIỆU (LUÔN HIỂN THỊ) -->
    <div class="sync-box" id="syncBox">
        <div class="upload-primary">
            <h3 style="margin-top:0; color: #1e40af; font-size: 18px; margin-bottom: 8px;">📥 Tải File Báo Cáo Lên Trực Tiếp</h3>
            <p style="color: #64748b; font-size: 13px; margin-bottom: 20px;">Hỗ trợ định dạng .csv, .xlsx, .xls xuất từ FastMoss</p>
            <input type="file" id="localFileInput" accept=".csv, .xlsx, .xls" style="padding: 12px; background: white; border: 1px solid #cbd5e1; border-radius: 8px; cursor: pointer; font-family: inherit; width: 80%; max-width: 400px; color: #475569;">
        </div>

        <!-- TÍNH NĂNG CHỌN FILE ĐÃ LƯU TRÊN ĐÁM MÂY -->
        <div class="upload-secondary" id="cloudFilesSection" style="display: none; border-top: 1px solid #e2e8f0; margin-top: 20px; padding-top: 20px;">
            <label style="font-weight: 600; color: #10b981; display: block; margin-bottom: 12px; font-size: 13px;">☁️ Mở lại Báo cáo đã phân tích trên Đám mây</label>
            <div class="input-group">
                <select id="cloudFileSelect" class="input-box" style="width: 350px;"></select>
                <button id="loadCloudBtn" class="action-btn sync-btn">Mở Báo Cáo</button>
            </div>
        </div>

        <div class="upload-secondary" style="border-top: none; padding-top: 10px;">
            <label style="font-weight: 600; color: #64748b; display: block; margin-bottom: 12px; font-size: 13px;">Hoặc quét thư mục Google Drive (Yêu cầu Apps Script)</label>
            <div class="input-group">
                <input type="text" id="folderInput" class="input-box" style="width: 350px;" placeholder="Dán Link Thư mục Google Drive...">
                <button id="findFilesBtn" class="action-btn" style="background: #94a3b8; color: white;">🔍 Quét</button>
            </div>
            <div id="fileSelectArea" class="input-group" style="display: none; margin-top: 15px;">
                <select id="driveFileSelect" class="input-box" style="width: 300px;"></select>
                <button id="fetchDataBtn" class="action-btn sync-btn">⚡ Tải Dữ Liệu</button>
            </div>
        </div>
        
        <div id="loadingStatus">Đang xử lý dữ liệu... Vui lòng đợi trong giây lát.</div>
        <div id="messageDisplay" class="msg-display"></div>
    </div>

    <div id="dashboardContent" style="display: none;">
        
        <div class="section-controls">
            <button id="btnAiAnalyze" class="ai-btn" onclick="generateGlobalInsights()">Phân tích Báo cáo bằng AI ✨</button>
            <div class="controls-right">
                <button id="exportPdfBtn" class="toggle-btn" style="border-color: #ef4444; color: #ef4444;" onclick="exportToPDF()">📄 Xuất PDF</button>
                <button id="clearCloudBtn" class="toggle-btn" style="border-color: #ef4444; color: #ef4444; display: none;" onclick="promptClearCloud()">🗑️ Xoá File Đám Mây Này</button>
                <button id="toggleChartsBtn" class="toggle-btn" onclick="toggleCharts()">Thu gọn biểu đồ ▴</button>
            </div>
        </div>

        <div id="aiInsightBox" class="ai-insight-box">
            <h3 style="margin-top:0; color: #6d28d9; display: flex; align-items: center; gap: 8px; font-size: 16px;">Phân Tích Báo Cáo Tự Động ✨</h3>
            <div id="aiInsightContent"></div>
        </div>

        <div class="kpi-container">
            <div class="kpi-card"><h3>Tổng Doanh Thu (GMV)</h3><p id="kpiRevenue">0 ₫</p></div>
            <div class="kpi-card"><h3>Tổng Lượt Bán (Sales)</h3><p id="kpiSales">0</p></div>
            <div class="kpi-card"><h3>Ước Tính Hoa Hồng</h3><p id="kpiComm">0 ₫</p></div>
        </div>

        <div class="charts-grid" id="chartsGridArea">
            <div class="chart-box"><div class="chart-header"><h3>Tỷ trọng Doanh thu</h3></div><div id="categoryChart" class="chart-content"></div></div>
            <div class="chart-box"><div class="chart-header"><h3>Top 10 Cửa Hàng</h3></div><div id="shopChart" class="chart-content"></div></div>
            <div class="chart-box"><div class="chart-header"><h3>Top 10 Sản phẩm Tăng trưởng</h3></div><div id="growthChart" class="chart-content"></div></div>
            <div class="chart-box"><div class="chart-header"><h3>Top 10 Sản phẩm (GMV)</h3></div><div id="productChart" class="chart-content"></div></div>
            <div class="chart-box"><div class="chart-header"><h3>Top 10 SP Hoa hồng cao nhất</h3></div><div id="commChart" class="chart-content"></div></div>
            <div class="chart-box"><div class="chart-header"><h3>Phân khúc giá trị</h3></div><div id="priceChart" class="chart-content"></div></div>
        </div>

        <div class="master-table-container" id="tableArea">
            <div class="filter-section">
                <div class="filter-group">
                    <label>Lọc Ngành hàng</label>
                    <select id="filterCategory"><option value="">Tất cả</option></select>
                </div>
                <div class="filter-group">
                    <label>Từ ngày</label>
                    <input type="date" id="filterStartDate">
                </div>
                <div class="filter-group">
                    <label>Đến ngày</label>
                    <input type="date" id="filterEndDate">
                </div>
                <div class="filter-group">
                    <label>Chế độ Dữ liệu</label>
                    <select id="filterVirtual">
                        <option value="all">Bao gồm tất cả</option>
                        <option value="exclude" selected>Dữ liệu sạch (Bỏ quà tặng...)</option>
                    </select>
                </div>
                <div class="filter-group" style="flex: 2; min-width: 200px;">
                    <label>Tìm từ khóa</label>
                    <input type="text" id="filterProduct" placeholder="Tên Sản phẩm / Cửa hàng...">
                </div>
            </div>

            <table class="data-table" id="masterTable">
                <thead>
                    <tr>
                        <th class="text-center">STT</th>
                        <th class="text-center">Hình Ảnh</th>
                        <th>Tên Sản Phẩm</th>
                        <th>Cửa Hàng</th>
                        <th class="text-center sortable" id="sortDate" onclick="handleSort('date')">Ngày Đăng <span class="sort-icon" id="iconDate">↕</span></th>
                        <th class="text-right sortable" id="sortPrice" onclick="handleSort('price')">Giá Bán <span class="sort-icon" id="iconPrice">↕</span></th>
                        <th class="text-right sortable" id="sortAov" onclick="handleSort('aov')">AOV <span class="sort-icon" id="iconAov">↕</span></th>
                        <th class="text-right sortable" id="sortSales" onclick="handleSort('sales')">Lượt Bán <span class="sort-icon" id="iconSales">↕</span></th>
                        <th class="text-right sortable" id="sortGmv" onclick="handleSort('gmv')">Doanh Thu <span class="sort-icon" id="iconGmv">↕</span></th>
                        <th class="text-right sortable" id="sortGrowth" onclick="handleSort('growth')">Tăng Trưởng <span class="sort-icon" id="iconGrowth">↕</span></th>
                        <th class="text-right sortable" id="sortComm" onclick="handleSort('comm')">% Hoa Hồng <span class="sort-icon" id="iconComm">↕</span></th>
                        <th class="text-right sortable" id="sortCommMoney" onclick="handleSort('commMoney')">Tiền Hoa Hồng <span class="sort-icon" id="iconCommMoney">↕</span></th>
                        <th class="text-center">Công Cụ AI</th>
                    </tr>
                </thead>
                <tbody id="masterTableBody"></tbody>
            </table>
            <div class="pagination-container" id="paginationControls"></div>
        </div>
    </div>
</div>

<!-- Modal AI Tools -->
<div id="aiModal" class="modal-overlay">
    <div class="modal-content">
        <div class="modal-header">
            <h3 id="aiModalTitle" style="margin:0; color: #1f2937;">✨ Trợ Lý AI</h3>
            <button class="modal-close" onclick="closeAiModal()">✖</button>
        </div>
        <div class="modal-body" id="aiModalBody">Đang tải dữ liệu...</div>
        <div style="text-align: right; margin-top: 15px; border-top: 1px solid #ddd; padding-top:15px;">
            <button class="action-btn" onclick="copyAiScript()" id="btnCopyScript">Sao chép kết quả</button>
        </div>
    </div>
</div>

<!-- Modal Xác nhận xoá dữ liệu đám mây -->
<div id="confirmModal" class="modal-overlay" style="z-index: 2000;">
    <div class="modal-content" style="max-width: 400px;">
        <h3 style="margin-top:0; color: #ef4444; border-bottom: 1px solid #e5e7eb; padding-bottom: 15px;">⚠️ Xác nhận Xoá Dữ Liệu</h3>
        <p style="color: #4b5563; font-size: 14px; line-height: 1.5; margin: 15px 0;">
            Hành động này sẽ xóa file báo cáo hiện tại khỏi đám mây của bạn. Bạn có chắc chắn không?
        </p>
        <div style="display: flex; justify-content: flex-end; gap: 10px; margin-top: 15px;">
            <button class="toggle-btn" onclick="document.getElementById('confirmModal').style.display='none'">Hủy</button>
            <button class="action-btn" style="background: #ef4444;" onclick="executeClearCloud()">Đồng ý Xoá</button>
        </div>
    </div>
</div>

<!-- Nút mở khung Chat AI -->
<button id="chatToggleBtn" class="chat-floating-btn" onclick="toggleChat()">
    💬 Chat với AI
</button>

<!-- Khung Chat AI -->
<div id="aiChatWindow" class="chat-window">
    <div class="chat-header">
        <span>🤖 Chatbot AI Kịch Bản & Data</span>
        <button onclick="toggleChat()" style="background:none;border:none;cursor:pointer;color:white;font-size:16px;">✖</button>
    </div>
    <div id="chatMessages" class="chat-messages">
        <div class="chat-msg ai">Chào bạn! Tôi là trợ lý AI. Dữ liệu bảng và các Kịch bản bạn yêu cầu tôi tạo sẽ tự động được lưu vào đây. Bạn cần hỗ trợ gì thêm không?</div>
    </div>
    <div class="chat-input-area">
        <input type="text" id="chatInput" placeholder="Nhập yêu cầu của bạn..." onkeypress="handleChatKeyPress(event)">
        <button onclick="sendChatMessage()">Gửi</button>
    </div>
</div>

<!-- FIREBASE CLOUD STORAGE & MAIN LOGIC -->
<script type="module">
    import { initializeApp } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js";
    import { getAuth, signInWithCustomToken, signInAnonymously, onAuthStateChanged } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-auth.js";
    import { getFirestore, doc, setDoc, getDoc, getDocs, collection, onSnapshot, addDoc, deleteDoc } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-firestore.js";

    // Khai báo biến Toàn cục (Global)
    window.globalData = []; 
    window.currentFilteredData = []; 
    window.currentPageDataForAI = [];
    window.currentPage = 1; 
    window.sortState = { price: 0, aov: 0, sales: 0, gmv: 0, growth: 0, comm: 0, commMoney: 0, date: 0 }; 
    window.itemsPerPage = 50;
    window.currentCloudDocId = null; // Quản lý ID file đang mở
    
    // Cloud Variables
    const isCloudEnabled = typeof __firebase_config !== 'undefined';
    const appId = typeof __app_id !== 'undefined' ? __app_id : 'default-app-id';
    let auth, db, currentUser = null;
    let chatMessages = [];
    let isAiThinking = false;
    let unsubscribeChat = null;

    // --- HIỂN THỊ THÔNG BÁO ---
    window.showMessage = function(msg, type = 'error') {
        const msgDiv = document.getElementById('messageDisplay');
        msgDiv.innerHTML = msg;
        if (type === 'error') {
            msgDiv.style.background = '#fee2e2'; msgDiv.style.color = '#ef4444';
        } else {
            msgDiv.style.background = '#dcfce7'; msgDiv.style.color = '#10b981';
        }
        msgDiv.style.display = 'block';
        document.getElementById('loadingStatus').style.display = 'none';
        setTimeout(() => { msgDiv.style.display = 'none'; }, 6000);
    }

    // --- KHỞI TẠO ĐÁM MÂY (FIREBASE) ---
    if (isCloudEnabled) {
        const firebaseConfig = JSON.parse(__firebase_config);
        const app = initializeApp(firebaseConfig);
        auth = getAuth(app);
        db = getFirestore(app);

        const initAuth = async () => {
            if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
                await signInWithCustomToken(auth, __initial_auth_token);
            } else {
                await signInAnonymously(auth);
            }
        };
        initAuth();

        onAuthStateChanged(auth, (user) => {
            currentUser = user;
            if (user) {
                document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đã xác thực đám mây. Đang tải danh sách...';
                loadCloudFileList();
                listenToChat();
            }
        });
    } else {
        document.getElementById('cloudSyncStatus').innerHTML = '💾 Chế độ chạy Offline cục bộ';
    }

    // TẢI DANH SÁCH FILE TỪ ĐÁM MÂY
    async function loadCloudFileList() {
        if (!currentUser || !isCloudEnabled) return;
        try {
            const querySnapshot = await getDocs(collection(db, 'artifacts', appId, 'users', currentUser.uid, 'saved_reports'));
            const select = document.getElementById('cloudFileSelect');
            select.innerHTML = '';
            
            if (querySnapshot.empty) {
                document.getElementById('cloudFilesSection').style.display = 'none';
                document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đám mây sẵn sàng';
                return;
            }
            
            document.getElementById('cloudFilesSection').style.display = 'block';
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đã tải danh sách báo cáo';
            
            querySnapshot.forEach((doc) => {
                const data = doc.data();
                const opt = document.createElement('option');
                opt.value = doc.id;
                opt.text = data.fileName || doc.id;
                select.appendChild(opt);
            });
        } catch(e) { 
            console.error("Lỗi list cloud:", e); 
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Lỗi tải danh sách';
        }
    }

    // SỰ KIỆN: NGƯỜI DÙNG BẤM MỞ FILE ĐÁM MÂY
    document.getElementById('loadCloudBtn').addEventListener('click', async () => {
        const docId = document.getElementById('cloudFileSelect').value;
        if(!docId) return;
        
        window.showMessage("Đang tải dữ liệu từ Đám mây...", "success");
        try {
            const docRef = doc(db, 'artifacts', appId, 'users', currentUser.uid, 'saved_reports', docId);
            const docSnap = await getDoc(docRef);
            if (docSnap.exists()) {
                const data = docSnap.data();
                window.globalData = JSON.parse(data.payload);
                window.currentCloudDocId = docId; // Cập nhật file hiện tại đang thao tác
                processLoadedCloudData(data.fileName);
            }
        } catch (e) { window.showMessage("Lỗi tải dữ liệu mây: " + e.message); }
    });

    // LƯU DỮ LIỆU BÁO CÁO LÊN ĐÁM MÂY TÁCH RIÊNG THEO TÊN FILE
    async function saveReportToCloud(data, fileName) {
        if (!currentUser || !isCloudEnabled) return;
        try {
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đang đồng bộ file...';
            let sortedToSave = [...data].sort((a, b) => b._gmvNum - a._gmvNum).slice(0, 1000);
            
            // Xử lý tên file để làm ID an toàn cho Database
            const safeDocId = fileName.replace(/[\/\.#$\[\]]/g, '_'); 
            
            const docRef = doc(db, 'artifacts', appId, 'users', currentUser.uid, 'saved_reports', safeDocId);
            await setDoc(docRef, { payload: JSON.stringify(sortedToSave), fileName: fileName, timestamp: Date.now() });
            
            window.currentCloudDocId = safeDocId;
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đã lưu báo cáo';
            document.getElementById('clearCloudBtn').style.display = 'inline-block';
            loadCloudFileList(); // Cập nhật lại danh sách Dropdown
        } catch (e) {
            console.error("Lỗi lưu mây:", e);
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Lỗi đồng bộ';
        }
    }

    // XỬ LÝ DỮ LIỆU KHI TẢI TỪ ĐÁM MÂY XUỐNG
    function processLoadedCloudData(fileName) {
        let uniqueCat = new Set();
        window.globalData.forEach(p => {
             if(p._category) uniqueCat.add(p._category);
        });
        const catSelect = document.getElementById('filterCategory');
        catSelect.innerHTML = '<option value="">Tất cả</option>';
        Array.from(uniqueCat).sort().forEach(c => catSelect.innerHTML += `<option value="${c}">${c}</option>`);

        document.getElementById('fileNameSubtitle').innerText = "Nguồn dữ liệu: " + fileName.toUpperCase();
        document.getElementById('fileNameSubtitle').style.display = 'block';
        
        // --- CHỈNH SỬA: KHÔNG ẨN SYNCBOX NỮA ĐỂ CÓ THỂ TIẾP TỤC TẢI FILE KHÁC ---
        // document.getElementById('syncBox').style.display = 'none'; 
        
        document.getElementById('dashboardContent').style.display = 'block';
        document.getElementById('clearCloudBtn').style.display = 'inline-block';

        window.applyFilters();
    }

    // --- QUẢN LÝ DỮ LIỆU ĐÁM MÂY (XOÁ FILE ĐANG MỞ) ---
    window.promptClearCloud = function() {
        document.getElementById('confirmModal').style.display = 'flex';
    }

    window.executeClearCloud = async function() {
        document.getElementById('confirmModal').style.display = 'none';
        if (!currentUser || !isCloudEnabled || !window.currentCloudDocId) return;
        document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đang xoá...';
        try {
            await deleteDoc(doc(db, 'artifacts', appId, 'users', currentUser.uid, 'saved_reports', window.currentCloudDocId));
            window.globalData = [];
            document.getElementById('dashboardContent').style.display = 'none';
            // document.getElementById('syncBox').style.display = 'block';
            document.getElementById('clearCloudBtn').style.display = 'none';
            document.getElementById('fileNameSubtitle').style.display = 'none';
            document.getElementById('cloudSyncStatus').innerHTML = '☁️ Đám mây đã cập nhật';
            window.showMessage("Đã xoá thành công file này khỏi Đám mây.", "success");
            
            // Cập nhật lại dropdown danh sách
            window.currentCloudDocId = null;
            loadCloudFileList(); 
        } catch(e) { window.showMessage("Lỗi xoá dữ liệu đám mây: " + e.message); }
    }

    // --- GEMINI API ---
    const apiKey = ""; 
    const geminiModel = "gemini-2.5-flash-preview-09-2025";

    async function callGeminiAPI(prompt, sysInstruction) {
        const url = `https://generativelanguage.googleapis.com/v1beta/models/${geminiModel}:generateContent?key=${apiKey}`;
        const payload = { 
            contents: [{ parts: [{ text: prompt }] }], 
            systemInstruction: { parts: [{ text: sysInstruction || "Bạn là chuyên gia phân tích bán hàng TikTok Shop." }] } 
        };
        for (let i = 0; i < 3; i++) {
            try {
                const response = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
                if (!response.ok) throw new Error(`Status: ${response.status}`);
                const data = await response.json();
                return data.candidates?.[0]?.content?.parts?.[0]?.text || "Không có phản hồi.";
            } catch (error) { if (i === 2) throw error; await new Promise(res => setTimeout(res, 1000 * (i+1))); }
        }
    }

    // --- CHATBOT UI & CLOUD SYNC ---
    window.toggleChat = function() {
        const chatWin = document.getElementById('aiChatWindow');
        chatWin.style.display = chatWin.style.display === 'flex' ? 'none' : 'flex';
        if (chatWin.style.display === 'flex') {
            document.getElementById('chatInput').focus();
            scrollToBottomChat();
        }
    }

    window.handleChatKeyPress = function(e) {
        if (e.key === 'Enter') window.sendChatMessage();
    }

    function renderChat() {
        const chatContainer = document.getElementById('chatMessages');
        chatContainer.innerHTML = '';
        chatMessages.forEach(m => {
            const msgDiv = document.createElement('div');
            msgDiv.className = `chat-msg ${m.type}`;
            msgDiv.innerHTML = m.text.replace(/\n/g, '<br>');
            chatContainer.appendChild(msgDiv);
        });
        if (isAiThinking) {
            const loaderDiv = document.createElement('div');
            loaderDiv.className = `chat-msg ai`;
            loaderDiv.innerHTML = '<span class="ai-loading"></span> Đang suy nghĩ...';
            chatContainer.appendChild(loaderDiv);
        }
        scrollToBottomChat();
    }

    function scrollToBottomChat() {
        const msgs = document.getElementById('chatMessages');
        msgs.scrollTop = msgs.scrollHeight;
    }

    function listenToChat() {
        if (!currentUser || !isCloudEnabled) return;
        const chatCol = collection(db, 'artifacts', appId, 'users', currentUser.uid, 'chat_history');
        unsubscribeChat = onSnapshot(chatCol, (snapshot) => {
            const msgs = [];
            snapshot.forEach(doc => msgs.push({ id: doc.id, ...doc.data() }));
            msgs.sort((a, b) => a.timestamp - b.timestamp); // Sort locally
            chatMessages = msgs.length > 0 ? msgs : [{text: "Chào bạn! Tôi là trợ lý AI. Dữ liệu bảng và các Kịch bản bạn yêu cầu tôi tạo sẽ tự động được lưu vào đây. Bạn cần hỗ trợ gì thêm không?", type: "ai", timestamp: 0}];
            renderChat();
        });
    }

    window.sendChatMessage = async function() {
        const input = document.getElementById('chatInput');
        const msg = input.value.trim();
        if(!msg) return;

        input.value = '';

        if (currentUser && isCloudEnabled) {
            await addDoc(collection(db, 'artifacts', appId, 'users', currentUser.uid, 'chat_history'), {
                text: msg, type: 'user', timestamp: Date.now()
            });
        } else {
            chatMessages.push({text: msg, type: 'user', timestamp: Date.now()});
            renderChat();
        }

        isAiThinking = true;
        renderChat();

        let tGmv = 0, tSales = 0;
        window.currentFilteredData.forEach(r => { tGmv += r._gmvNum; tSales += r._salesNum; });
        let topProd = [...window.currentFilteredData].sort((a,b) => b._gmvNum - a._gmvNum).slice(0,3).map(p => p._productName).join(' | ');
        let dataContext = `Dữ liệu Dashboard hiện tại: Tổng GMV là ${formatCurrencyShort(tGmv)}, Tổng đơn hàng là ${formatNumber(tSales)}. Top 3 sản phẩm nổi bật: ${topProd}. `;
        const sysPrompt = "Bạn là trợ lý AI trên trang Dashboard phân tích dữ liệu TikTok Shop. Trả lời người dùng ngắn gọn (tối đa 4-5 câu).";

        try {
            const response = await callGeminiAPI(`${dataContext} Câu hỏi: "${msg}"`, sysPrompt);
            if (currentUser && isCloudEnabled) {
                await addDoc(collection(db, 'artifacts', appId, 'users', currentUser.uid, 'chat_history'), {
                    text: response, type: 'ai', timestamp: Date.now()
                });
            } else {
                chatMessages.push({text: response, type: 'ai', timestamp: Date.now()});
            }
        } catch (err) {
            const errMsg = "Lỗi AI: " + err.message;
            if (currentUser && isCloudEnabled) {
                await addDoc(collection(db, 'artifacts', appId, 'users', currentUser.uid, 'chat_history'), { text: errMsg, type: 'ai', timestamp: Date.now() });
            } else { chatMessages.push({text: errMsg, type: 'ai', timestamp: Date.now()}); }
        }

        isAiThinking = false;
        renderChat();
    }

    // --- CÁC HÀM AI CHO BẢNG DỮ LIỆU ---
    window.generateGlobalInsights = async function() {
        const btn = document.getElementById('btnAiAnalyze'), box = document.getElementById('aiInsightBox'), content = document.getElementById('aiInsightContent');
        if (box.style.display === 'block') { box.style.display = 'none'; btn.innerText = 'Phân tích Báo cáo bằng AI ✨'; return; }
        btn.disabled = true; btn.innerText = 'Đang phân tích...'; box.style.display = 'block'; content.innerHTML = '<span class="ai-loading"></span> Đang xử lý lượng lớn dữ liệu để lên chiến lược...';
        
        let tGmv = 0, tSales = 0; 
        window.currentFilteredData.forEach(r => { tGmv += r._gmvNum; tSales += r._salesNum; });
        let topProd = [...window.currentFilteredData].sort((a,b) => b._gmvNum - a._gmvNum).slice(0,3).map(p => p._productName);
        let topGrowth = [...window.currentFilteredData].sort((a,b) => b._growthNum - a._growthNum).slice(0,3).map(p => p._productName);

        try {
            const aiResponse = await callGeminiAPI(`Phân tích tóm tắt tình hình TikTok Shop: GMV: ${formatCurrencyShort(tGmv)}, Số đơn: ${formatNumber(tSales)}. Top 3 SP doanh thu cao nhất: ${topProd.join(', ')}. Top 3 SP tăng trưởng mạnh nhất: ${topGrowth.join(', ')}. Cho 1 lời khuyên thực tế để tối ưu.`);
            content.innerHTML = aiResponse.replace(/\n/g, '<br>');
        } catch (err) { content.innerHTML = `<span style="color:red;">Lỗi AI: ${err.message}</span>`; } 
        finally { btn.disabled = false; btn.innerText = 'Ẩn Phân tích ✨'; }
    }

    function openModalLoading(title) {
        const modal = document.getElementById('aiModal');
        document.getElementById('aiModalTitle').innerHTML = `✨ ${title}`;
        document.getElementById('aiModalBody').innerHTML = '<div style="text-align:center; padding: 30px;"><span class="ai-loading"></span> Đang sáng tạo nội dung, vui lòng đợi vài giây...</div>';
        document.getElementById('btnCopyScript').style.display = 'none';
        modal.style.display = 'flex';
    }

    function setModalContent(content, productName, typeName) {
        const body = document.getElementById('aiModalBody');
        body.innerHTML = content.replace(/\n/g, '<br>');
        document.getElementById('btnCopyScript').style.display = 'inline-block';
        body.setAttribute('data-script', content);

        if (currentUser && isCloudEnabled) {
            const aiMsg = `📄 Đã tạo **${typeName}** cho sản phẩm: "${productName}"\n\n${content}`;
            addDoc(collection(db, 'artifacts', appId, 'users', currentUser.uid, 'chat_history'), {
                text: aiMsg, type: 'ai', timestamp: Date.now()
            }).catch(e => console.error("Lỗi lưu kịch bản vào chat", e));
        }
    }

    window.generateVideoScript = async function(index) {
        const product = window.currentPageDataForAI[index];
        if (!product) return;
        openModalLoading("Kịch Bản Video TikTok");
        try {
            const sys = "Bạn là người sáng tạo nội dung TikTok triệu view. Viết kịch bản video dọc, nhịp độ nhanh.";
            const prompt = `Viết kịch bản video TikTok 30-45s bán SP: "${product._productName}", Giá: ${product._priceStr}, Đã bán: ${product._salesNum} đơn. Dùng mô típ giật gân ở đầu, lồng ghép số đơn đã bán để tăng uy tín, kết thúc kêu gọi bấm giỏ hàng.`;
            const script = await callGeminiAPI(prompt, sys);
            setModalContent(script, product._productName, "Kịch bản Video TikTok");
        } catch (err) { document.getElementById('aiModalBody').innerHTML = `<span style="color:red;">Lỗi AI: ${err.message}</span>`; }
    }

    window.optimizeSEO = async function(index) {
        const product = window.currentPageDataForAI[index];
        if (!product) return;
        openModalLoading("Tối Ưu SEO & Tiêu Đề");
        try {
            const sys = "Bạn là chuyên gia SEO TikTok Shop. Đưa ra các gợi ý tối ưu hiển thị sản phẩm để dễ lên xu hướng.";
            const prompt = `Sản phẩm: "${product._productName}". Danh mục: ${product._category || 'Không rõ'}. Hãy đề xuất: 1. 3 Tiêu đề chuẩn SEO giật tít. 2. 5-7 Hashtag xu hướng. 3. 2 dòng mô tả nổi bật.`;
            const script = await callGeminiAPI(prompt, sys);
            setModalContent(script, product._productName, "Đề xuất SEO & Tiêu đề");
        } catch (err) { document.getElementById('aiModalBody').innerHTML = `<span style="color:red;">Lỗi AI: ${err.message}</span>`; }
    }

    window.generateLivestreamScript = async function(index) {
        const product = window.currentPageDataForAI[index];
        if (!product) return;
        openModalLoading("Kịch Bản Livestream Chốt Sale");
        try {
            const sys = "Bạn là KOC/Idol Livestream TikTok nghìn đơn. Thiết kế kịch bản live năng lượng cao, giữ chân người xem tốt.";
            const prompt = `Sản phẩm: "${product._productName}". Giá: ${product._priceStr}. Đã bán: ${product._salesNum} đơn. Lên kịch bản mini 3-5 phút livestream: 1p ghim SP & nêu vấn đề, Demo/Test lồng ghép uy tín số đơn, Kêu gọi chốt đơn gấp bằng FOMO.`;
            const script = await callGeminiAPI(prompt, sys);
            setModalContent(script, product._productName, "Kịch bản Livestream");
        } catch (err) { document.getElementById('aiModalBody').innerHTML = `<span style="color:red;">Lỗi AI: ${err.message}</span>`; }
    }

    window.closeAiModal = function() { document.getElementById('aiModal').style.display = 'none'; }
    window.copyAiScript = function() {
        const text = document.getElementById('aiModalBody').getAttribute('data-script');
        if (text) {
            const t = document.createElement("textarea"); t.value = text; document.body.appendChild(t); t.select(); document.execCommand("copy"); document.body.removeChild(t);
            document.getElementById('btnCopyScript').innerText = 'Đã copy! ✔️'; setTimeout(()=>document.getElementById('btnCopyScript').innerText='Sao chép kết quả', 2000);
        }
    }

    // --- TIỆN ÍCH CHUYỂN ĐỔI & UI ---
    const formatVND = (num) => new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(num).replace('₫', '₫');
    const formatNumber = (num) => new Intl.NumberFormat('vi-VN').format(num);
    const formatCurrencyShort = (num) => {
        if (num >= 1e9) return (num / 1e9).toFixed(2).replace(/\.00$/, '') + ' tỷ ₫';
        if (num >= 1e6) return (num / 1e6).toFixed(2).replace(/\.00$/, '') + ' tr ₫';
        if (num >= 1e3) return (num / 1e3).toFixed(0) + 'k ₫';
        return formatVND(num);
    };
    const wrapText = (str, len = 35) => str ? str.match(new RegExp(`.{1,${len}}(?:\\s|$)`, 'g'))?.join('<br>') || str : "";
    const virtualKeywords = ["quà tặng", "thẻ bảo hành", "thẻ cào", "thẻ cảm ơn", "hàng tặng không bán", "card cám ơn", "card thank you"];

    window.toggleCharts = function() {
        const grid = document.getElementById('chartsGridArea');
        grid.classList.toggle('hidden-charts');
        document.getElementById('toggleChartsBtn').innerHTML = grid.classList.contains('hidden-charts') ? 'Hiển thị biểu đồ ▾' : 'Thu gọn biểu đồ ▴';
    };

    // --- XUẤT BÁO CÁO (PDF) ---
    window.exportToPDF = function() {
        if (!window.currentFilteredData || window.currentFilteredData.length === 0) {
            window.showMessage("Không có dữ liệu để xuất PDF!");
            return;
        }
        window.showMessage("Đang chuẩn bị xuất PDF trang đầu tiên...", "success");

        const originalPage = window.currentPage;
        window.currentPage = 1; 
        renderTableWithPagination(window.globalSortedDataForPagination);

        setTimeout(() => {
            window.print();
            window.currentPage = originalPage;
            renderTableWithPagination(window.globalSortedDataForPagination);
        }, 800);
    }

    // --- SỰ KIỆN TẢI FILE TỪ MÁY TÍNH ---
    document.getElementById('localFileInput').addEventListener('change', function(e) {
        window.showMessage("Đang đọc file...", "success");
        const file = e.target.files[0];
        if (!file) return;
        // KHÔNG ẨN DASHBOARD TRƯỚC NỮA ĐỂ TRÁNH GIÁN ĐOẠN HIỂN THỊ QUÁ KHỨ
        
        const reader = new FileReader();
        reader.onload = function(ev) {
            try {
                let wb = XLSX.read(new Uint8Array(ev.target.result), {type: 'array'});
                let sheetData = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {defval: "", raw: false});
                processRawData(sheetData, file.name);
            } catch (err) { window.showMessage("Lỗi phân tích file: Định dạng không được hỗ trợ."); }
            // Giải phóng value để có thể chọn lại cùng 1 file nếu cần
            document.getElementById('localFileInput').value = '';
        };
        reader.onerror = function() { window.showMessage("Lỗi khi đọc file từ hệ điều hành."); };
        reader.readAsArrayBuffer(file);
    });

    // --- SỰ KIỆN QUÉT DRIVE ---
    document.getElementById('findFilesBtn').addEventListener('click', function() {
        const folderLink = document.getElementById('folderInput').value;
        if(!folderLink) return window.showMessage("Vui lòng dán Link Thư mục Google Drive!");
        if (typeof google === 'undefined' || typeof google.script === 'undefined') {
            return window.showMessage("LƯU Ý: Chức năng quét Drive tự động chỉ chạy trên Google Apps Script. Vui lòng sử dụng tính năng 'Tải File Báo Cáo Lên Trực Tiếp' ở ô bên trên!");
        }

        window.showMessage("Đang kết nối Google Drive...", "success");
        document.getElementById('fileSelectArea').style.display = 'none';

        google.script.run
            .withSuccessHandler(files => {
                document.getElementById('loadingStatus').style.display = 'none';
                if (!files || files.length === 0) return window.showMessage("Thư mục trống hoặc không có file Excel/CSV hợp lệ.");
                document.getElementById('driveFileSelect').innerHTML = files.map(f => `<option value="${f.id}" data-mime="${f.mimeType}">📄 ${f.name}</option>`).join('');
                document.getElementById('fileSelectArea').style.display = 'flex';
            })
            .withFailureHandler(err => window.showMessage("Lỗi kết nối Google Drive: " + err.message))
            .getFilesInFolder(folderLink);
    });

    document.getElementById('fetchDataBtn').addEventListener('click', function() {
        const sel = document.getElementById('driveFileSelect');
        const id = sel.value, mime = sel.options[sel.selectedIndex].getAttribute('data-mime'), name = sel.options[sel.selectedIndex].text.replace("📄 ", "");
        
        window.showMessage("Đang tải dữ liệu...", "success");
        
        google.script.run
            .withSuccessHandler(res => {
                try {
                    let wb = XLSX.read(res.content, {type: res.type === 'csv' ? 'string' : 'base64'});
                    let sheetData = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {defval: "", raw: false});
                    processRawData(sheetData, name);
                } catch (e) { window.showMessage("Lỗi đọc cấu trúc file Excel: " + e.message); }
            })
            .withFailureHandler(err => window.showMessage("Lỗi tải nội dung file: " + err.message))
            .getFastFileContent(id, mime);
    });

    // --- HÀM XỬ LÝ DỮ LIỆU CỐT LÕI ---
    function processRawData(rawData, fileName) {
        try {
            if (!rawData || rawData.length === 0) throw new Error("File trống hoặc không có dữ liệu để hiển thị.");
            window.globalData = []; let uniqueCat = new Set();
            let minDate = Infinity; let maxDate = -Infinity;
            
            rawData.forEach(row => {
                let p = {};
                const getV = (keys) => { 
                    for(let k of keys) { 
                        if(row[k] !== undefined && row[k] !== "") return row[k]; 
                        for (let rowKey in row) {
                            if (String(rowKey).replace(/^\uFEFF/, '').trim().toLowerCase() === String(k).trim().toLowerCase()) return row[rowKey];
                        }
                    } return ""; 
                };

                p._productName = String(getV(['Tên sản phẩm', 'Tiêu đề sản phẩm']) || "");
                if(!p._productName) return; 

                p._image = String(getV(['Hình sản phẩm', 'Hình ảnh sản phẩm']) || "");
                p._shop = String(getV(['Tên cửa hàng', 'Cửa hàng']) || "");
                p._linkProduct = String(getV(['Chi tiết sản phẩm TikTok', 'Liên kết sản phẩm TikTok']) || "#");
                
                let catFull = String(getV(['Danh mục sản phẩm']) || "");
                p._category = catFull.includes('-') ? catFull.split('-')[0].trim() : catFull.trim();
                if(p._category) uniqueCat.add(p._category);

                let dateStr = String(getV(['Ngày dự kiến niêm yết', 'Ngày đăng']) || "N/A");
                p._dateShort = dateStr !== "N/A" ? dateStr.split(' ')[0] : "N/A"; 
                p._dateNum = dateStr !== "N/A" ? new Date(dateStr).getTime() : 0; 

                if (p._dateNum > 0) {
                    if (p._dateNum < minDate) minDate = p._dateNum;
                    if (p._dateNum > maxDate) maxDate = p._dateNum;
                }

                let priceStr = String(getV(['Giá sản phẩm']) || "0"); p._priceStr = priceStr; 
                let mPrice = priceStr.replace(/\./g,'').replace(/₫/g,'').replace(/,/g,'').match(/\d+/); 
                p._priceNum = mPrice ? parseInt(mPrice[0]) : 0;

                p._salesNum = parseInt(getV(['Số lượng bán', 'Lượt bán', 'Tổng số lượng bán'])) || 0;
                p._gmvNum = parseFloat(String(getV(['Doanh thu', 'Tổng doanh thu'])).replace(/[^0-9.-]+/g,"")) || 0;
                p._aovNum = p._salesNum > 0 ? (p._gmvNum / p._salesNum) : p._priceNum;

                let commStr = String(getV(['Tỷ lệ hoa hồng', 'Hoa hồng']) || "0%");
                p._commNum = parseFloat(commStr.replace('%', '').replace(',', '.')) || 0;
                p._commMoneyNum = p._aovNum * (p._commNum / 100);
                p._commTotalNum = p._gmvNum * (p._commNum / 100);

                let growthStr = String(getV(['Tỷ lệ tăng trưởng doanh số', 'Tăng trưởng']) || "0%");
                p._growthNum = parseFloat(growthStr.replace('%', '').replace(',', '.')) || 0;
                p._growthStr = growthStr;

                window.globalData.push(p);
            });

            if (window.globalData.length === 0) throw new Error("Không tìm thấy các cột số liệu tương thích.");

            const catSelect = document.getElementById('filterCategory');
            catSelect.innerHTML = '<option value="">Tất cả danh mục</option>';
            Array.from(uniqueCat).sort().forEach(c => catSelect.innerHTML += `<option value="${c}">${c}</option>`);

            if (minDate !== Infinity && maxDate !== -Infinity) {
                const offset = new Date().getTimezoneOffset() * 60000;
                document.getElementById('filterStartDate').value = new Date(minDate - offset).toISOString().split('T')[0];
                document.getElementById('filterEndDate').value = new Date(maxDate - offset).toISOString().split('T')[0];
            } else {
                document.getElementById('filterStartDate').value = '';
                document.getElementById('filterEndDate').value = '';
            }

            window.globalData.sort((a, b) => b._gmvNum - a._gmvNum);
            
            // XUẤT LÊN CLOUD (Lưu kèm fileName)
            saveReportToCloud(window.globalData, fileName);

            document.getElementById('fileNameSubtitle').innerText = "Nguồn dữ liệu: " + fileName.toUpperCase();
            document.getElementById('fileNameSubtitle').style.display = 'block';
            
            // --- CHỈNH SỬA: KHÔNG ẨN SYNCBOX NỮA ĐỂ CÓ THỂ TIẾP TỤC TẢI FILE KHÁC ---
            // document.getElementById('syncBox').style.display = 'none'; 

            document.getElementById('dashboardContent').style.display = 'block';
            
            window.applyFilters();
        } catch (e) { window.showMessage(e.message); }
    }

    window.applyFilters = function() {
        window.currentPage = 1; 
        const cFilt = document.getElementById('filterCategory').value.toLowerCase();
        const pFilt = document.getElementById('filterProduct').value.toLowerCase();
        const vFilt = document.getElementById('filterVirtual').value; 
        
        const startDateVal = document.getElementById('filterStartDate').value;
        const endDateVal = document.getElementById('filterEndDate').value;
        const startTimestamp = startDateVal ? new Date(startDateVal).getTime() : 0;
        const endTimestamp = endDateVal ? new Date(endDateVal).getTime() + 86399999 : Infinity;
        
        window.currentFilteredData = window.globalData.filter(row => {
            let cat = String(row._category).toLowerCase(), pName = String(row._productName).toLowerCase(), shop = String(row._shop).toLowerCase();
            let mCat = (cFilt === "" || cat.includes(cFilt));
            let mProd = (pFilt === "" || pName.includes(pFilt) || shop.includes(pFilt));
            let mVirt = vFilt === 'exclude' ? !virtualKeywords.some(kw => pName.includes(kw)) : true; 
            let mDate = (row._dateNum === 0) || (row._dateNum >= startTimestamp && row._dateNum <= endTimestamp);
            
            return mCat && mProd && mVirt && mDate;
        });

        processKPIsAndCharts(window.currentFilteredData); window.applySorting();
    }

    function processKPIsAndCharts(data) {
        let tGmv = 0, tSales = 0, tComm = 0;
        let cObj = {}, pObj = {}, sObj = {}, cmObj = {}, prObj = { 'Dưới 100k':0, '100k-200k':0, '200k-300k':0, '300k-500k':0, 'Trên 500k':0 };

        data.forEach(r => {
            let cat = r._category, pn = r._productName, sh = r._shop, g = r._gmvNum;
            tGmv += g; tSales += r._salesNum; tComm += r._commTotalNum;
            
            if(cat) cObj[cat] = (cObj[cat] || 0) + g;
            if(pn) { pObj[pn] = (pObj[pn] || 0) + g; cmObj[pn] = (cmObj[pn] || 0) + r._commTotalNum; }
            if(sh) sObj[sh] = (sObj[sh] || 0) + g;

            let p = r._priceNum;
            if (p<100000) prObj['Dưới 100k'] += g; else if(p<200000) prObj['100k-200k'] += g; else if(p<300000) prObj['200k-300k'] += g; else if(p<500000) prObj['300k-500k'] += g; else prObj['Trên 500k'] += g;
        });

        document.getElementById('kpiRevenue').innerText = formatCurrencyShort(tGmv); 
        document.getElementById('kpiSales').innerText = formatNumber(tSales);
        document.getElementById('kpiComm').innerText = formatCurrencyShort(tComm);

        let lC = { font: { size: 10 }, paper_bgcolor: 'rgba(0,0,0,0)', plot_bgcolor: 'rgba(0,0,0,0)', showlegend: false, hoverlabel: { align: 'left' } };
        let cfg = { responsive: true, displayModeBar: false }; 

        let cSort = Object.entries(cObj).sort((a,b)=>b[1]-a[1]);
        Plotly.newPlot('categoryChart', [{ values: cSort.map(d=>d[1]), labels: cSort.map(d=>d[0].substring(0,18)+'...'), text: cSort.map(d=>wrapText(d[0],30)), customdata: cSort.map(d=>formatCurrencyShort(d[1])), type: 'pie', hole: 0.5, textinfo: 'percent', textposition: 'inside', domain: {x: [0,0.55]}, marker: { colors: ['#10b981', '#3b82f6', '#f59e0b', '#8b5cf6', '#ef4444', '#06b6d4', '#64748b'] }, hovertemplate: '<b>%{text}</b><br>GMV: %{customdata}<extra></extra>' }], { ...lC, margin:{t:30,b:30,l:10,r:10}, showlegend: true, legend: { orientation: 'v', y: 0.5, x: 0.6, yanchor: 'middle' } }, cfg);

        let sSort = Object.entries(sObj).sort((a,b)=>a[1]-b[1]).slice(-10);
        Plotly.newPlot('shopChart', [{ type: 'bar', x: sSort.map(s=>s[1]/1000000), y: sSort.map(s=>s[0].substring(0,18)+'...'), text: sSort.map(s=>formatCurrencyShort(s[1])), textposition: 'auto', customdata: sSort.map(s=>[formatCurrencyShort(s[1]), wrapText(s[0],40)]), orientation: 'h', marker:{color:'#10b981'}, hovertemplate: '<b>%{customdata[1]}</b><br>GMV: %{customdata[0]}<extra></extra>' }], { ...lC, margin:{t:30,b:50,l:140,r:40}, xaxis:{visible:false}, yaxis:{type:'categorical',categoryorder:'total ascending'} }, cfg);

        let pSort = Object.entries(pObj).sort((a,b)=>a[1]-b[1]).slice(-10);
        Plotly.newPlot('productChart', [{ type: 'bar', x: pSort.map(s=>s[1]/1000000), y: pSort.map(s=>s[0].substring(0,18)+'...'), text: pSort.map(s=>formatCurrencyShort(s[1])), textposition: 'auto', customdata: pSort.map(s=>[formatCurrencyShort(s[1]), wrapText(s[0],40)]), orientation: 'h', marker:{color:'#3b82f6'}, hovertemplate: '<b>%{customdata[1]}</b><br>GMV: %{customdata[0]}<extra></extra>' }], { ...lC, margin:{t:30,b:50,l:140,r:40}, xaxis:{visible:false}, yaxis:{type:'categorical',categoryorder:'total ascending'} }, cfg);

        let cmSort = Object.entries(cmObj).sort((a,b)=>a[1]-b[1]).slice(-10);
        Plotly.newPlot('commChart', [{ type: 'bar', x: cmSort.map(s=>s[1]/1000000), y: cmSort.map(s=>s[0].substring(0,18)+'...'), text: cmSort.map(s=>formatCurrencyShort(s[1])), textposition: 'auto', customdata: cmSort.map(s=>[formatCurrencyShort(s[1]), wrapText(s[0],40)]), orientation: 'h', marker:{color:'#f59e0b'}, hovertemplate: '<b>%{customdata[1]}</b><br>Tiền Hoa Hồng: %{customdata[0]}<extra></extra>' }], { ...lC, margin:{t:30,b:50,l:140,r:40}, xaxis:{visible:false}, yaxis:{type:'categorical',categoryorder:'total ascending'} }, cfg);

        let grSort = [...data].sort((a,b)=>b._growthNum - a._growthNum).slice(0,10).reverse();
        Plotly.newPlot('growthChart', [{ type: 'bar', x: grSort.map(s=>s._growthNum), y: grSort.map(s=>s._productName.substring(0,18)+'...'), text: grSort.map(s=>s._growthNum + '%'), textposition: 'auto', customdata: grSort.map(s=>[s._growthNum + '%', wrapText(s._productName,40)]), orientation: 'h', marker:{color:'#8b5cf6'}, hovertemplate: '<b>%{customdata[1]}</b><br>Tăng Trưởng: %{customdata[0]}<extra></extra>' }], { ...lC, margin:{t:30,b:50,l:140,r:40}, xaxis:{visible:false}, yaxis:{type:'categorical',categoryorder:'total ascending'} }, cfg);

        Plotly.newPlot('priceChart', [{ x: Object.keys(prObj), y: Object.values(prObj).map(v=>v/1000000), text: Object.values(prObj).map(v=>formatCurrencyShort(v)), textposition: 'auto', customdata: Object.entries(prObj).map(e=>[formatCurrencyShort(e[1]), e[0]]), type: 'bar', marker:{color:'#06b6d4'}, hovertemplate: 'Phân khúc: <b>%{customdata[1]}</b><br>GMV: %{customdata[0]}<extra></extra>' }], { ...lC, margin:{t:30,b:80,l:50,r:20}, xaxis:{tickangle:-45}, yaxis:{visible:false} }, cfg);
    }

    window.handleSort = function(col) {
        window.currentPage = 1; let nextState = window.sortState[col] === 0 ? 1 : (window.sortState[col] === 1 ? -1 : 0);
        for (let key in window.sortState) {
            window.sortState[key] = 0; 
            let el = document.getElementById('icon' + key.charAt(0).toUpperCase() + key.slice(1));
            let th = document.getElementById('sort' + key.charAt(0).toUpperCase() + key.slice(1));
            if(el) el.innerText = '↕';
            if(th) th.classList.remove('sort-active');
        }
        window.sortState[col] = nextState; 
        
        let actEl = document.getElementById('icon' + col.charAt(0).toUpperCase() + col.slice(1));
        let actTh = document.getElementById('sort' + col.charAt(0).toUpperCase() + col.slice(1));
        if(actEl) actEl.innerText = nextState === 1 ? '▼' : (nextState === -1 ? '▲' : '↕');
        if(actTh) actTh.classList.toggle('sort-active', nextState !== 0);
        
        window.applySorting();
    }

    window.applySorting = function() {
        let d = [...window.currentFilteredData];
        let st = window.sortState;
        if (st.price !== 0) d.sort((a, b) => st.price === 1 ? b._priceNum - a._priceNum : a._priceNum - b._priceNum);
        else if (st.aov !== 0) d.sort((a, b) => st.aov === 1 ? b._aovNum - a._aovNum : a._aovNum - b._aovNum);
        else if (st.sales !== 0) d.sort((a, b) => st.sales === 1 ? b._salesNum - a._salesNum : a._salesNum - b._salesNum);
        else if (st.gmv !== 0) d.sort((a, b) => st.gmv === 1 ? b._gmvNum - a._gmvNum : a._gmvNum - b._gmvNum);
        else if (st.growth !== 0) d.sort((a, b) => st.growth === 1 ? b._growthNum - a._growthNum : a._growthNum - b._growthNum);
        else if (st.comm !== 0) d.sort((a, b) => st.comm === 1 ? b._commNum - a._commNum : a._commNum - b._commNum);
        else if (st.commMoney !== 0) d.sort((a, b) => st.commMoney === 1 ? b._commMoneyNum - a._commMoneyNum : a._commMoneyNum - b._commMoneyNum);
        else if (st.date !== 0) d.sort((a, b) => st.date === 1 ? b._dateNum - a._dateNum : a._dateNum - b._dateNum);
        else d.sort((a, b) => b._gmvNum - a._gmvNum); 
        renderTableWithPagination(d);
    }

    function renderTableWithPagination(fullData) {
        window.globalSortedDataForPagination = fullData;
        const totalPages = Math.ceil(fullData.length / window.itemsPerPage) || 1;
        if (window.currentPage > totalPages) window.currentPage = totalPages; 
        
        const start = (window.currentPage - 1) * window.itemsPerPage;
        const pageData = fullData.slice(start, start + window.itemsPerPage);
        window.currentPageDataForAI = pageData; 
        
        const tbody = document.getElementById('masterTableBody');
        tbody.innerHTML = ''; 
        if(pageData.length === 0) { tbody.innerHTML = `<tr><td colspan="13" class="text-center" style="padding:40px; color:#ef4444; font-size: 14px;">Không có dữ liệu! Vui lòng kiểm tra lại từ khóa hoặc bộ lọc.</td></tr>`; }

        pageData.forEach((row, idx) => {
            let clrGrowth = row._growthNum >= 0 ? '#10b981' : '#ef4444';
            tbody.innerHTML += `
                <tr>
                    <td class="text-center">${start + idx + 1}</td>
                    <td class="text-center img-cell"><img src="${row._image}" onerror="this.src='https://via.placeholder.com/60?text=No+Img'"></td>
                    <td class="product-name-cell"><a href="${row._linkProduct}" target="_blank">${row._productName}</a></td>
                    <td class="product-name-cell">${row._shop}</td>
                    <td class="text-center">${row._dateShort}</td>
                    <td class="text-right">${row._priceStr}</td>
                    <td class="text-right" style="color:#8b5cf6;">${formatVND(Math.round(row._aovNum))}</td>
                    <td class="text-right">${formatNumber(row._salesNum)}</td>
                    <td class="text-right" style="color:#3b82f6; font-weight:700;">${formatVND(row._gmvNum)}</td>
                    <td class="text-right" style="color:${clrGrowth}; font-weight:700;">${row._growthStr}</td>
                    <td class="text-right">${row._commNum}%</td>
                    <td class="text-right" style="color:#f59e0b; font-weight:700;">${formatVND(Math.round(row._commMoneyNum))}</td>
                    <td class="text-center">
                        <div class="ai-btn-group">
                            <button class="row-ai-btn" onclick="window.generateVideoScript(${idx})">Kịch bản <span>✨</span></button>
                            <button class="row-ai-btn btn-seo" onclick="window.optimizeSEO(${idx})">Tối ưu SEO <span>✨</span></button>
                            <button class="row-ai-btn btn-live" onclick="window.generateLivestreamScript(${idx})">Livestream <span>✨</span></button>
                        </div>
                    </td>
                </tr>
            `;
        });
        document.getElementById('paginationControls').innerHTML = `
            <button class="page-btn" onclick="window.currentPage--; window.applySorting()" ${window.currentPage===1?'disabled':''}>&laquo; Trước</button>
            <span class="page-info">Trang ${window.currentPage} / ${totalPages}</span>
            <button class="page-btn" onclick="window.currentPage++; window.applySorting()" ${window.currentPage===totalPages?'disabled':''}>Sau &raquo;</button>
        `;
    }

    document.getElementById('filterCategory').addEventListener('change', window.applyFilters);
    document.getElementById('filterProduct').addEventListener('input', window.applyFilters);
    document.getElementById('filterVirtual').addEventListener('change', window.applyFilters);
    document.getElementById('filterStartDate').addEventListener('change', window.applyFilters);
    document.getElementById('filterEndDate').addEventListener('change', window.applyFilters);
</script>

</body>
</html>
