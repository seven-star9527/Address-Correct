require('dotenv').config();
const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const { Client } = require('@googlemaps/google-maps-services-js');
const fs = require('fs');
const path = require('path');

const app = express();
const upload = multer({ dest: 'uploads/' });

// 1. 确保下载文件的目录存在
const downloadDir = path.join(__dirname, 'public/downloads');
if (!fs.existsSync(downloadDir)) {
    fs.mkdirSync(downloadDir, { recursive: true });
}

app.use(express.static('public'));
app.use(express.json());

// 2. 初始化 Google Maps Client
const client = new Client({
    config: { timeout: 20000 }
});

// --- 工具函数 ---
const getColumnValue = (row, possibleNames) => {
    const keys = Object.keys(row);
    const matchKey = keys.find(key => possibleNames.some(name => key.trim() === name || key.trim().includes(name)));
    return matchKey ? row[matchKey] : undefined;
};

const findKey = (row, possibleNames) => {
    const keys = Object.keys(row);
    return keys.find(key => possibleNames.some(name => key.trim() === name || key.trim().includes(name)));
};

// Google API 封装
const geocodeAddress = async (addressStr) => {
    try {
        const response = await client.geocode({
            params: { address: addressStr, key: process.env.GOOGLE_MAPS_API_KEY },
        });

        if (response.data.results.length === 0) return null;

        const result = response.data.results[0];
        const comps = result.address_components;

        const getComp = (type) => {
            const c = comps.find(x => x.types.includes(type));
            return c ? c.long_name : '';
        };
        const getShort = (type) => {
            const c = comps.find(x => x.types.includes(type));
            return c ? c.short_name : '';
        };

        return {
            formatted_address: result.formatted_address,
            street_number: getComp('street_number'),
            route: getComp('route'),
            city: getComp('locality') || getComp('administrative_area_level_2'), 
            state: getComp('administrative_area_level_1'),
            state_short: getShort('administrative_area_level_1'),
            zip: getComp('postal_code'),
            country: getComp('country'),
            location_type: result.geometry.location_type
        };
    } catch (error) {
        if (error.response) console.error("API Error Response:", error.response.data);
        else console.error("API Error Message:", error.message);
        return null; 
    }
};

// --- 主处理路由 ---
app.post('/api/process-orders', upload.single('file'), async (req, res) => {
    if (!req.file) return res.status(400).json({ error: '请上传文件' });

    try {
        const workbook = xlsx.readFile(req.file.path);
        const sheetName = workbook.SheetNames[0];
        let rawData = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" }); 
        const results = [];

        // console.log(`正在处理 ${rawData.length} 条数据...`);

        for (let i = 0; i < rawData.length; i++) {
            let row = rawData[i];
            
            // 读取字段
            const orderId = getColumnValue(row, ['系统单号', 'System ID', 'Order ID']) || 'Unknown';
            const rawZip = String(getColumnValue(row, ['邮编', 'Zip', 'Postal']) || '').trim();
            const rawState = String(getColumnValue(row, ['省/州', 'State', 'Province']) || '').trim();
            const rawCity = String(getColumnValue(row, ['城市', 'City']) || '').trim();
            const addressLine1 = getColumnValue(row, ['地址行1', 'Address 1', 'Street 1']) || '';
            const addressLine2 = getColumnValue(row, ['地址行2', 'Address 2', 'Street 2']) || '';
            const country = getColumnValue(row, ['国家', 'Country']) || '';

            const searchAddress = `${addressLine1} ${addressLine2}, ${rawCity}, ${rawState}, ${country}`;
            
            let processedItem = {
                orderId: orderId,
                issueType: '无异常',
                original: { address: searchAddress, zip: rawZip, state: rawState, city: rawCity },
                corrected: null,
                needsFix: false
            };

            // 调用 API
            let googleData = null;
            try {
                googleData = await geocodeAddress(searchAddress);
            } catch(e) { /* ignore */ }

            if (googleData) {
                // --- 业务逻辑 1: 香港/无邮编地区强制填 999077 (修正版) ---
                // 必须在校验逻辑之前执行，确保中文“中国香港”也能识别
                const isHK = country.includes('Hong Kong') || country.includes('HK') || 
                             country.includes('香港') || // 兼容中文
                             googleData.country.includes('Hong Kong');
                
                if (!googleData.zip && isHK) {
                    googleData.zip = '999077';
                }

                const issues = [];
                const gZip = googleData.zip || '';
                const gState = googleData.state || '';

                // --- 校验比对逻辑 ---
                if (!rawZip && gZip) {
                    issues.push('补全邮编');
                } else if (rawZip && gZip && rawZip.replace(/\s/g,'') !== gZip.replace(/\s/g,'')) {
                     if (!gZip.startsWith(rawZip)) issues.push('邮编错误');
                } else if (!rawZip && !gZip) {
                    // 业务逻辑 2: 精度不足
                    issues.push('无法获取邮编(精度不足)'); 
                }

                // 州/省校验
                if (!rawState) issues.push('州缺失');
                else if (gState) {
                     const normRaw = rawState.toLowerCase();
                     const normG = gState.toLowerCase();
                     const normGShort = (googleData.state_short || '').toLowerCase();
                     if (!normG.includes(normRaw) && normRaw !== normGShort) {
                         issues.push('州错误');
                     }
                }

                if (issues.length > 0) {
                    processedItem.needsFix = true;
                    processedItem.issueType = issues.join(', ');
                    processedItem.corrected = googleData;

                    // 回填数据
                    const keyZip = findKey(row, ['邮编', 'Zip', 'Postal']);
                    const keyState = findKey(row, ['省/州', 'State', 'Province']);
                    const keyCity = findKey(row, ['城市', 'City']);
                    
                    if (keyZip && gZip) row[keyZip] = gZip;
                    if (keyState && gState) row[keyState] = gState;
                    if (keyCity && googleData.city) row[keyCity] = googleData.city;
                    row['系统备注'] = `[自动修正] ${issues.join(', ')}`;
                }

            } else {
                processedItem.issueType = 'API未识别';
                processedItem.needsFix = true;
                row['系统备注'] = '[警告] Google无法识别此地址';
            }

            results.push(processedItem);
        }

        // 生成 Excel
        const newSheet = xlsx.utils.json_to_sheet(rawData);
        const newWorkbook = xlsx.utils.book_new();
        xlsx.utils.book_append_sheet(newWorkbook, newSheet, "修正结果");
        
        const timestamp = new Date().getTime();
        const downloadFilename = `fixed_orders_${timestamp}.xlsx`;
        const downloadPath = path.join(downloadDir, downloadFilename);
        xlsx.writeFile(newWorkbook, downloadPath);

        if(req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);

        res.json({ 
            total: results.length, 
            fixCount: results.filter(r => r.needsFix).length, 
            data: results.filter(r => r.needsFix),
            downloadUrl: `/downloads/${downloadFilename}`
        });

    } catch (error) {
        if(req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
        res.status(500).json({ error: '处理失败: ' + error.message });
    }
});

// 单个查询 API (复用逻辑)
app.post('/api/verify-single', async (req, res) => {
    const { address } = req.body;
    if (!address) return res.status(400).json({ error: '地址为空' });
    try {
        const googleData = await geocodeAddress(address);
        if (!googleData) return res.status(404).json({ found: false });
        
        // 同样应用香港补全逻辑
        const isHK = googleData.country.includes('Hong Kong');
        if (!googleData.zip && isHK) googleData.zip = '999077';
        
        res.json({ found: true, data: googleData });
    } catch (e) { res.status(500).json({ error: '查询失败' }); }
});

const PORT = process.env.PORT || 3001;
app.listen(PORT, '0.0.0.0', () => {
    console.log(`Tool running at http://198.18.0.1:${PORT}`);
});