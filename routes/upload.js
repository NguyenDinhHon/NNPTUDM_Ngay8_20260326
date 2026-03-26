var express = require("express");
var router = express.Router();
let { uploadExcel, uploadImage } = require('../utils/uploadHandler')
let path = require('path')
let excelJs = require('exceljs')
let categoriesModel = require('../schemas/categories')
let productsModel = require('../schemas/products')
let inventoriesModel = require('../schemas/inventories')
let usersModel = require('../schemas/users')
let rolesModel = require('../schemas/roles')
let mongoose = require('mongoose')
let slugify = require('slugify')
let crypto = require('crypto')
let mailHandler = require('../utils/mailHandler')

function getCellText(cellValue) {
    if (cellValue === null || cellValue === undefined) return ""

    // exceljs formula cell: { formula, result }
    if (typeof cellValue === 'object') {
        if (typeof cellValue.text === 'string') return cellValue.text
        if (typeof cellValue.result === 'string' || typeof cellValue.result === 'number') return String(cellValue.result)
        if (typeof cellValue.hyperlink === 'string') return cellValue.hyperlink
        if (Array.isArray(cellValue.richText)) {
            return cellValue.richText.map(t => t.text || '').join('')
        }
    }

    return String(cellValue)
}

router.post('/one_file', uploadImage.single('file'), function (req, res, next) {
    res.send({
        filename: req.file.filename,
        path: req.file.path,
        size: req.file.size
    })
})
router.post('/multiple_file', uploadImage.array('files', 5), function (req, res, next) {
    console.log(req.body);
    res.send(req.files.map(f => {
        return {
            filename: f.filename,
            path: f.path,
            size: f.size
        }
    }))
})
router.get('/:filename', function (req, res, next) {
    let pathFile = path.join(__dirname, '../uploads', req.params.filename)
    res.sendFile(pathFile)
})
router.post('/excel', uploadExcel.single('file'), async function (req, res, next) {
    //workbook->worksheet->row/column->cell
    let workBook = new excelJs.Workbook();
    let pathFile = path.join(__dirname, '../uploads', req.file.filename)
    await workBook.xlsx.readFile(pathFile)
    let worksheet = workBook.worksheets[0];
    let categories = await categoriesModel.find({})
    let categoriesMap = new Map();
    for (const category of categories) {
        categoriesMap.set(category.name, category.id);
    }
    let getProducts = await productsModel.find({})
    let getSKU = getProducts.map(p => p.sku)
    let getTitle = getProducts.map(p => p.title)
    let result = [];
    for (let index = 2; index <= worksheet.rowCount; index++) {
        let rowError = [];
        const row = worksheet.getRow(index)
        let sku = row.getCell(1).value;
        let title = row.getCell(2).value;
        let category = row.getCell(3).value;
        let price = Number.parseInt(row.getCell(4).value);
        let stock = Number.parseInt(row.getCell(5).value);

        if (price < 0 || isNaN(price)) {
            rowError.push("price phai la so duong")
        }
        if (stock < 0 || isNaN(stock)) {
            rowError.push("stock phai la so duong")
        }
        if (!categoriesMap.has(category)) {
            rowError.push("category khong hop le")
        }
        if (getSKU.includes(sku)) {
            rowError.push("sku da ton tai")
        }
        if (getTitle.includes(title)) {
            rowError.push("title da ton tai")
        }
        if (rowError.length > 0) {
            result.push({
                success: false,
                data: rowError
            })
            continue;
        }
        let session = await mongoose.startSession();
        session.startTransaction()
        try {
            let newProduct = new productsModel({
                sku: sku,
                title: title,
                slug: slugify(title, {
                    replacement: '-',
                    remove: undefined,
                    lower: true,
                    strict: true
                }),
                price: price,
                description: title,
                category: categoriesMap.get(category),
            })
            await newProduct.save({ session })
            let newInventory = new inventoriesModel({
                product: newProduct._id,
                stock: stock
            })
            await newInventory.save({ session })
            await newInventory.populate('product')
            await session.commitTransaction();
            await session.endSession()
            result.push({
                success: true,
                data: newInventory
            })
        } catch (error) {
            await session.abortTransaction();
            await session.endSession()
            result.push({
                success: false,
                data: error.message
            })
        }
    }
    res.send(result)
})

router.post('/users_excel', uploadExcel.single('file'), async function (req, res, next) {
    try {
        let roleUser = await rolesModel.findOne({
            name: { $in: ['USER', 'user'] },
            isDeleted: false
        })
        if (!roleUser) {
            return res.status(400).send({ message: "role USER khong ton tai" })
        }

        let workBook = new excelJs.Workbook();
        let pathFile = path.join(__dirname, '../uploads', req.file.filename)
        await workBook.xlsx.readFile(pathFile)
        let worksheet = workBook.worksheets[0];
        let result = [];

        for (let index = 2; index <= worksheet.rowCount; index++) {
            const row = worksheet.getRow(index)
            let username = getCellText(row.getCell(1).value);
            let email = getCellText(row.getCell(2).value);

            username = username ? String(username).trim() : "";
            email = email ? String(email).trim().toLowerCase() : "";

            if (!username || !email) {
                result.push({
                    row: index,
                    success: false,
                    message: "username/email khong duoc rong"
                })
                continue;
            }

            if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
                result.push({
                    row: index,
                    success: false,
                    message: "email khong hop le"
                })
                continue;
            }

            const existed = await usersModel.findOne({
                $or: [{ username }, { email }],
                isDeleted: false
            })
            if (existed) {
                result.push({
                    row: index,
                    success: false,
                    message: "username hoac email da ton tai"
                })
                continue;
            }

            const randomPassword = crypto.randomBytes(24).toString('base64').replace(/[^a-zA-Z0-9]/g, '').slice(0, 16);
            try {
                const newUser = new usersModel({
                    username,
                    email,
                    password: randomPassword,
                    role: roleUser._id
                })
                await newUser.save();
                await mailHandler.sendAccountPasswordMail(email, username, randomPassword)

                result.push({
                    row: index,
                    success: true,
                    data: {
                        _id: newUser._id,
                        username: newUser.username,
                        email: newUser.email
                    }
                })
            } catch (error) {
                result.push({
                    row: index,
                    success: false,
                    message: error.message
                })
            }
        }

        res.send({
            total: result.length,
            successCount: result.filter(i => i.success).length,
            failedCount: result.filter(i => !i.success).length,
            items: result
        })
    } catch (error) {
        res.status(400).send({ message: error.message })
    }
})
module.exports = router;