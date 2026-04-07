/* Client scripts module */
import ExcelJS from "excel.js";

declare const document: any;
declare const Blob: any;
declare const URL: any;

const CoDa = Context.data;

interface IRow {
    iconClass: string,
    iconName: string,
    name: string,
    result?: string,
    comment?: string,
    filesData?: IFileData[],
    date?: string
}

interface IFileData {
    name: string,
    link: string
}

class Logging {
	constructor(
		app_code: string, // Обозначение ошибки в коде
		level : string, // Уровень лога, см. выше
		content : string, // Содержимое лога
		sendToTelegram : boolean = false, // Отправлять ли лог в ТГ бот
		whoShouldNotify? : string[] | undefined, // Массив email, кого необходимо уведомлять о логе
		location_category ? : string | undefined, // Тип местоположения
		location? : string | undefined, // Местоположение
		url? : string | undefined // URL при отладке REST запросов
	) {
		if (Imports && Imports.logs) {
			const newLog = Imports.logs.app.logs.create()
			newLog.data.namespace = Namespace.code
			newLog.data.process_name = Context.data.__name
			newLog.data.processID = Context.data.__id
			newLog.data.level = Imports.logs.app.logs.fields.level.data.variants.find(x => x.code == level)! as TEnum<Enum$logging_data$logs$level>
			newLog.data.app_code = app_code
			newLog.data.content = content;
			newLog.data.sendToTelegram = sendToTelegram;
			newLog.data.whoShouldNotifyString = whoShouldNotify?.join(";") ;
			newLog.data.url = url;
			newLog.data.location = location;
			newLog.data.location_category = Imports.logs.app.logs.fields.location_category.data.variants.find(x => x.code == location_category)! as TEnum<Enum$logging_data$logs$location_category>

			this.init(newLog)
		}
	}

	async init(newLog: BaseApplicationItem<Application$logging_data$logs$Data, Application$logging_data$logs$Params>){
		newLog.data.date_time = new Datetime()
		await newLog.save()
	}
}

/**
 * Функция срабатывает при инициализации виджета
 */
async function onInit(): Promise<void> {
    try {
        if (!CoDa.approvalSheets) return;

        const approvalSheet = JSON.parse(CoDa.approvalSheets);
        if (!approvalSheet || !approvalSheet.length) return;

        initializeWidgetState();

        for (const approvalRow of approvalSheet) {
            let rowData: IRow;
            if (approvalRow.respondent !== "разделитель") {
                rowData = await processApprovalRow(approvalRow);
            } else {                
                rowData = await setSeparator();
            }
            CoDa.json.push(rowData);
        }
    } catch (error) {
        new Logging(
            'onInit',
            'error',
            error.message,
            true,
            ['ynbessono1@redsecurity.ru'],
            'widget',
            'Approval sheet',
            System.company.url
        );
    }
}

/**
 * Инициализирует начальное состояние виджета
 */
function initializeWidgetState(): void {
    CoDa.json = [];
}

/**
 * Обрабатывает одну строку согласования и возвращает данные для отображения
 * @param approvalRow - строка согласования из данных
 * @returns IRow - данные строки для виджета
 */
async function processApprovalRow(approvalRow: any): Promise<IRow> {
    const { iconClass, iconName, result } = getStatusIconsAndResult(approvalRow.result);
    CoDa.result = result;
    CoDa.status = iconClass;
    const respondent = await getRespondentName(approvalRow.respondent);
    const filesData = await getFileData(approvalRow.files);
    const date = formatDate(approvalRow.date);

    return {
        iconName,
        iconClass,
        name: respondent ?? '',
        result,
        comment: approvalRow.comment ?? '',
        filesData,
        date
    };
}

/**
 * Обрабатывает одну строку согласования и возвращает данные для отображения
 * @param approvalRow - строка согласования из данных
 * @returns IRow - данные строки для виджета
 */
async function setSeparator(): Promise<IRow> {
    return {
        iconClass: 'separator',
        iconName: 'separator',
        name: 'separator',
    };
}

/**
 * Получает иконки и результат на основе статуса согласования
 * @param resultStatus - статус согласования ('Отклонить', 'Согласовать' или другой)
 * @returns Объект с иконкой, классом и результатом
 */
function getStatusIconsAndResult(resultStatus: string): {
    iconClass: string;
    iconName: string;
    result: string;
} {
    switch (resultStatus) {
        case 'Отклонить':
            return {
                iconClass: 'status-rejected',
                iconName: 'denied',
                result: 'Отклонено'
            };
        case 'Согласовать':
            return {
                iconClass: 'status-approved',
                iconName: 'check_circle',
                result: 'Согласовано'
            };
        case 'На доработку':
            return {
                iconClass: 'status-wait',
                iconName: 'clock',
                result: 'На доработке'
            };
        default:
            return {
                iconClass: 'status-wait',
                iconName: 'clock',
                result: 'На согласовании'
            };
    }
}

/**
 * Получает имя согласующего по ID
 * @param respondentId - ID пользователя
 * @returns Имя пользователя или null
 */
async function getRespondentName(respondentId: string): Promise<string | null> {
    const user = await System.users.search()
        .where((f, g) => g.and(
            f.__deletedAt.eq(null),
            f.__id.eq(respondentId)
        ))
        .first();

    return user?.data.__name ?? null;
}

/**
 * Получает данные о файлах и формирует HTML-строку ссылок
 * @param fileIds - массив ID файлов
 * @returns Объект с HTML-строкой и массивом данных файлов
 */
async function getFileData(fileIds: string[] | undefined): Promise<IFileData[]> {
    if (!fileIds || !fileIds.length) return [];

    const files = await System.files.search()
        .where((f, g) => g.and(
        f.__deletedAt.eq(null),
        f.__id.in(fileIds)
        ))
        .all();

    if (!files || !files.length) return [];

    const filesData: IFileData[] = [];

    for (const file of files) {
        const fileLink = `${System.company.url}/sd_for_sm/applications(p:preview/${file.data.__id}/readonly)?active=true&isTmp=true`;

        filesData.push({
            name: file?.data.__name,
            link: fileLink
        });
    }

    return filesData;
}

/**
 * Форматирует дату в формат DD.MM.YYYY
 * @param date - объект даты с полями day, month, year
 * @returns Отформатированная строка даты или пустая строка
 */
function formatDate(date: { day: number; month: number; year: number } | undefined): string {
    if (!date) return '';

    const pad = (num: number): string => num < 10 ? `0${num}` : `${num}`;
    return `${pad(date.day)}.${pad(date.month)}.${date.year}`;
}

async function downloadFile(): Promise<void> {
    try {
        if (!CoDa.json) return;

        await convertToExcel();
    } catch(e) {
		new Logging(
			'downloadFile()',
			'error',
			e.message,
			true,
			["ynbessono1@redsecurity.ru"],
			"widget",
			"Approval sheet",
			System.company.url
		)
    }
}

async function convertToExcel(): Promise<void> {
    try {
        // Инициализируем библиотеку
        const workbook = new ExcelJS.Workbook();

        // Создаём лист
        const sheet = workbook.addWorksheet("Лист согласования", { properties: { tabColor: { argb: "9bc2e6" } } });

        // Заголовки колонок
        const headerRow = sheet.addRow([
            'Согласующий',
            'Статус',
            'Дата',
            'Комментарий',
            'Файлы'
        ])

        // Стили
        headerRow.font = { bold: true, size: 10 };
        headerRow.eachCell((cell: any) => {
            cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
        })

        // Заполняем таблицу
        let rowIndex = 1;
        for (const approvalRow of CoDa.json as IRow[]) {
            if (approvalRow.name !== "separator") {
                const dataRow = sheet.addRow([
                    approvalRow.name,
                    approvalRow.result,
                    approvalRow.date,
                    approvalRow.comment,
                    ''
                ])

                dataRow.font = { bold: false, size: 10 }
                dataRow.eachCell((cell: any) => {
                    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
                })
                dataRow.getCell(3).numFmt = 'dd/mm/yyyy';

                if (approvalRow.filesData && approvalRow.filesData.length) addHyperLinks(approvalRow.filesData, dataRow, sheet, rowIndex)
            } else {
                const dataRow = sheet.addRow([
                    '',
                    '',
                    '',
                    '',
                    ''
                ])

                dataRow.height = 5;
            }
            rowIndex++;
        }

        // Установка ширины столбцов
        sheet.getColumn(1).width = 40;
        sheet.getColumn(2).width = 20;
        sheet.getColumn(3).width = 20;
        sheet.getColumn(4).width = 40;
        sheet.getColumn(5).width = 40;

        // Стилизуем ячейки
        sheet.eachRow((row: any) => {
            row.eachCell((cell: any) => {
                cell.border = {
                    top: { style: 'thin' },
                    bottom: { style: 'thin' },
                    left: { style: 'thin' },
                    right: { style: 'thin' }
                }
            })
        })

        // Экспорт в файл
        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], { type: "application/octet-stream" });
        const link = document.createElement("a");
        link.href = URL.createObjectURL(blob);
        link.download = "table_approval_list.xlsx";
        link.click()
    } catch(e) {
        throw new Error(`convertToExcel ${JSON.stringify(e)}`)
    }
}

function addHyperLinks(filesData: IFileData[], dataRow: any, sheet: any, rowIndex: number) {
    try {
        dataRow.getCell(5).value = {
            text : filesData[0].name,
            hyperlink : filesData[0].link,
            tooltip : filesData[0].name
        }
        const filesCnt = filesData.length;
        for (let index=1; index < filesCnt; index++) {
            const dataRow = sheet.addRow([
                '',
                '',
                '',
                '',
                ''
            ])

            dataRow.getCell(5).value = {
                text : filesData[index].name,
                hyperlink : filesData[index].link,
                tooltip : filesData[index].name
            }

            dataRow.font = { bold: false, size: 10 }
            dataRow.eachCell((cell: any) => {
                cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
            })
        }

        sheet.mergeCells(`A${rowIndex+1}:A${rowIndex+filesCnt}`)
        sheet.mergeCells(`B${rowIndex+1}:B${rowIndex+filesCnt}`)
        sheet.mergeCells(`C${rowIndex+1}:C${rowIndex+filesCnt}`)
        sheet.mergeCells(`D${rowIndex+1}:D${rowIndex+filesCnt}`)

    } catch(e) {
        throw new Error(`addHyperLinks ${e}`)
    }
}