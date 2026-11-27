const express = require('express');
const cors = require('cors');
const path = require('path');

const authRoutes = require('./src/routes/auth.routes');
const cropsRoutes = require('./src/routes/crops.routes');
const ordersRoutes = require('./src/routes/orders.routes');
const investmentsRoutes = require('./src/routes/investments.routes');
const carriersRoutes = require('./src/routes/carriers.routes');
const aiRoutes = require('./src/routes/ai.routes');
const messagesRoutes = require('./src/routes/messages.routes');
const adminRoutes = require('./src/routes/admin.routes');
const pricesRoutes = require('./src/routes/prices.routes');
const trackingRoutes = require('./src/routes/tracking.routes');

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(cors());
app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// تخديم الملفات الثابتة (Public SPA + Assets + Screens)
app.use(express.static(path.join(__dirname, 'public')));
app.use('/assets', express.static(path.join(__dirname, 'assets')));
app.use('/screens', express.static(path.join(__dirname, 'screens')));
app.use('/archive-screens', express.static(path.join(__dirname, 'صفحات_الواجهات_المستقلة')));

// مسارات واجهات برمجة التطبيقات (REST APIs)
app.use('/api/auth', authRoutes);
app.use('/api/crops', cropsRoutes);
app.use('/api/orders', ordersRoutes);
app.use('/api/investments', investmentsRoutes);
app.use('/api/carriers', carriersRoutes);
app.use('/api/ai', aiRoutes);
app.use('/api/messages', messagesRoutes);
app.use('/api/admin', adminRoutes);
app.use('/api/prices', pricesRoutes);
app.use('/api/tracking', trackingRoutes);

// فحص صحة الخادم
app.get('/api/health', (req, res) => {
  res.json({
    status: 'healthy',
    system: 'منصة الجوف الزراعية الذكية (Al-Jawf Agrico Platform)',
    environment: 'MVP Prototype',
    timestamp: new Date().toISOString()
  });
});

// المسار الافتراضي لتوجيه أي طلب إلى تطبيق الويب الرئيسي
app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// بدء تشغيل الخادم
if (require.main === module) {
  app.listen(PORT, () => {
    console.log('===================================================================');
    console.log(`🚀 تم تشغيل خادم منصة الجوف الزراعية بنجاح على المنفذ: http://localhost:${PORT}`);
    console.log('🌾 النموذج الأولي التفاعلي (MVP) جاهز للاستخدام ومزود بالبيانات التجريبية الكاملة');
    console.log('===================================================================');
  });
}

module.exports = app;
