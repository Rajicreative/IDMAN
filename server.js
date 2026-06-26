const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const multer = require('multer');
const cloudinary = require('cloudinary').v2;
const ExcelJS = require('exceljs');
const archiver = require('archiver');
const axios = require('axios');
const dotenv = require('dotenv');

dotenv.config();
const app = express();

app.use(cors());
app.use(express.json());

// MongoDB Connection
mongoose.connect(process.env.MONGO_URI)
    .then(() => console.log('MongoDB Connected Successfully'))
    .catch(err => console.error('MongoDB Connection Error:', err));

// Cloudinary Configuration
cloudinary.config({
    cloud_name: process.env.CLOUDINARY_CLOUD_NAME,
    api_key: process.env.CLOUDINARY_API_KEY,
    api_secret: process.env.CLOUDINARY_API_SECRET
});

// Multer Memory Storage Setup (ഫയൽ താല്കാലികമായി റാമിൽ സൂക്ഷിക്കാൻ)
const storage = multer.memoryStorage();
const upload = multer({ storage: storage });

// Student Schema
const studentSchema = new mongoose.Schema({
    name: String,
    class: String, // Example: "1std", "2ndstd"
    admissionNumber: { type: String, unique: true },
    gender: String,
    guardianPrefix: String, // S/o അല്ലെങ്കിൽ D/o
    guardianName: String,
    houseName: String,
    place: String,
    mobile: String,
    photoUrl: String,       // Cloudinary ഇമേജ് ലിങ്ക്
    photoPublicId: String   // ഫോട്ടോ റീപ്ലേസ് ചെയ്യാൻ Cloudinary ID ആവശ്യമാണ്
});
const Student = mongoose.model('Student', studentSchema);

/* ==========================================================================
   ROUTE 1: STUDENT DATA SAVE & UPDATE (With Cloudinary)
   ========================================================================== */
app.post('/api/student', upload.single('photo'), async (req, res) => {
    try {
        const { name, class: className, admissionNumber, gender, guardianPrefix, guardianName, houseName, place, mobile } = req.body;

        // മുൻപ് ഈ അഡ്മിഷൻ നമ്പറിൽ കുട്ടി ഉണ്ടോ എന്ന് പരിശോധിക്കുന്നു
        let existingStudent = await Student.findOne({ admissionNumber });
        
        let photoUrl = existingStudent ? existingStudent.photoUrl : "";
        let photoPublicId = existingStudent ? existingStudent.photoPublicId : "";

        // പുതിയ ഫോട്ടോ അപ്‌ലോഡ് ചെയ്തിട്ടുണ്ടെങ്കിൽ മാത്രം Cloudinary-ലേക്ക് അയക്കുന്നു
        if (req.file) {
            // മുൻപ് ഒരു ഫോട്ടോ ഉണ്ടെങ്കിൽ അത് Cloudinary-ൽ നിന്ന് ഡിലീറ്റ് ചെയ്യുക
            if (photoPublicId) {
                await cloudinary.uploader.destroy(photoPublicId);
            }

            // പുതിയ ഫോട്ടോ അപ്‌ലോഡ് ചെയ്യുന്നു (ഫയൽ നെയിം അഡ്മിഷൻ നമ്പർ ആയിരിക്കും)
            const uploadResult = await new Promise((resolve, reject) => {
                const stream = cloudinary.uploader.upload_stream(
                    {
                        folder: 'idpedia_students',
                        public_id: admissionNumber,
                        overwrite: true
                    },
                    (error, result) => {
                        if (error) reject(error);
                        else resolve(result);
                    }
                );
                stream.end(req.file.buffer);
            });

            photoUrl = uploadResult.secure_url;
            photoPublicId = uploadResult.public_id;
        }

        const studentData = {
            name,
            class: className.toLowerCase().replace(/\s+/g, ''),
            admissionNumber,
            gender,
            guardianPrefix,
            guardianName,
            houseName,
            place,
            mobile,
            photoUrl,
            photoPublicId
        };

        // ഡാറ്റാബേസിൽ അപ്ഡേറ്റ് ചെയ്യുകയോ പുതുതായി ചേർക്കുകയോ ചെയ്യുന്നു (Upsert)
        const savedStudent = await Student.findOneAndUpdate(
            { admissionNumber },
            studentData,
            { new: true, upsert: true }
        );

        res.status(200).json({ message: 'Data Saved Successfully', student: savedStudent });

    } catch (error) {
        console.error(error);
        res.status(500).json({ error: 'Internal Server Error' });
    }
});

/* ==========================================================================
   ROUTE 2: EXCEL DOWNLOAD BY CLASS (Official Admin Only)
   ========================================================================== */
app.get('/api/official/download-excel/:className', async (req, res) => {
    try {
        const className = req.params.className.toLowerCase().replace(/\s+/g, '');
        const students = await Student.find({ class: className });

        if (students.length === 0) {
            return res.status(404).json({ message: 'ഈ ക്ലാസ്സിൽ കുട്ടികളുടെ വിവരങ്ങൾ ലഭ്യമല്ല.' });
        }

        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet(className.toUpperCase());

        worksheet.columns = [
            { header: 'Admission No', key: 'admissionNumber', width: 15 },
            { header: 'Student Name', key: 'name', width: 25 },
            { header: 'Class', key: 'class', width: 10 },
            { header: 'Gender', key: 'gender', width: 10 },
            { header: 'Guardian Relation', key: 'guardianPrefix', width: 15 },
            { header: 'Guardian Name', key: 'guardianName', width: 25 },
            { header: 'House Name', key: 'houseName', width: 25 },
            { header: 'Place', key: 'place', width: 20 },
            { header: 'Mobile Number', key: 'mobile', width: 15 },
            { header: 'Photo Link', key: 'photoUrl', width: 40 }
        ];

        students.forEach(student => {
            worksheet.addRow(student);
        });

        worksheet.getRow(1).font = { bold: true };

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename=${className}.xlsx`);

        await workbook.xlsx.write(res);
        res.end();

    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

/* ==========================================================================
   ROUTE 3: ZIP DOWNLOAD OF PHOTOS BY CLASS (Official Admin Only)
   ========================================================================== */
app.get('/api/official/download-zip/:className', async (req, res) => {
    try {
        const className = req.params.className.toLowerCase().replace(/\s+/g, '');
        const students = await Student.find({ class: className });

        if (students.length === 0) {
            return res.status(404).json({ message: 'ഈ ക്ലാസ്സിൽ ഫോട്ടോകൾ ഒന്നും ലഭ്യമല്ല.' });
        }

        const archive = archiver('zip', { zlib: { level: 9 } });
        res.setHeader('Content-Type', 'application/zip');
        res.setHeader('Content-Disposition', `attachment; filename=${className}_photos.zip`);
        archive.pipe(res);

        for (const student of students) {
            if (student.photoUrl) {
                try {
                    const response = await axios({
                        url: student.photoUrl,
                        method: 'GET',
                        responseType: 'stream'
                    });
                    archive.append(response.data, { name: `${student.admissionNumber}.jpg` });
                } catch (imgError) {
                    console.error(`ഫോട്ടോ ഡൗൺലോഡ് ചെയ്യാൻ സാധിച്ചില്ല: ${student.admissionNumber}`);
                }
            }
        }

        await archive.finalize();

    } catch (error) {
        res.status(500).json({ error: error.message });
    }
});

const PORT = process.env.PORT || 5000;
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
