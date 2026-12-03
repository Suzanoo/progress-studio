"""Presentation-only resources. English IDs are stable; values never enter engines."""

GUIDE = {
    "amount.source.xml": ("Use XML field", "ใช้ฟิลด์จาก XML"),
    "amount.source.later": ("Enter in Excel later", "กรอกใน Excel ภายหลัง"),
    "amount.later.help": ("Start weights at 1 (milestones 0). Edit Amounts in Excel, then F9 / Save and Progress Rebuild. EV Contract Values remain separate.", "เริ่มน้ำหนักที่ 1 (Milestone 0) แก้ Amount ใน Excel แล้ว F9 / Save และ Rebuild Progress ส่วน Contract Value ของ EV กรอกแยกต่างหาก"),
    "preview.summary": ("Ordinary: {ordinary} | Positive: {positive} | Zero: {zero} | Milestones: {milestones} (zero weight) | Valid-value total: {total:,.2f}", "กิจกรรมทั่วไป: {ordinary} | บวก: {positive} | ศูนย์: {zero} | Milestone: {milestones} (น้ำหนักศูนย์) | รวมค่าที่ถูกต้อง: {total:,.2f}"),
    "preview.blocked": ("Create blocked: {count} issue(s). {error}", "ยังสร้างไม่ได้: พบ {count} ปัญหา รายละเอียด: {error}"),
    "preview.precision": ("Values retain workbook numeric precision; two decimals are display only.", "ค่าคงความละเอียดตามตัวเลขของ Workbook ทศนิยมสองตำแหน่งใช้แสดงผลเท่านั้น"),
    "home.title": ("Your progress workbook", "เริ่มต้นใช้งาน Progress Studio"),
    "home.flow": ("Select XML  →  Create Excel  →  Update Progress", "เลือก XML  →  สร้าง Excel  →  บันทึกความก้าวหน้า"),
    "home.create": ("Create workbook", "สร้าง Workbook"),
    "home.create_help": ("Create an Excel progress workbook from P6 / MSP XML.", "สร้างไฟล์ Excel จาก P6 / MSP XML"),
    "home.rebuild": ("Rebuild workbook", "อัปเดต Workbook"),
    "home.rebuild_help": ("Refresh views from your saved Excel workbook.", "อัปเดตมุมมองจากไฟล์ Excel ที่บันทึกแล้ว"),
    "home.mapping": ("BOQ Mapping", "จับคู่ BOQ"),
    "home.mapping_help": ("Allocate BOQ amounts to activities.", "เชื่อมมูลค่า BOQ กับกิจกรรม"),
    "home.payment": ("Payment", "งวดงาน"),
    "home.payment_help": ("Prepare requirements and Payment Breakdown.", "จัดเตรียมข้อมูลและสรุปผลงานงวดงาน"),
    "home.optional": ("Optional", "ทางเลือก"),
    "guide.title": ("Help / Quick Guide", "วิธีใช้"),
    "guide.view": ("View guide", "ดูวิธีใช้"),
    "guide.back": ("Back to Home", "กลับหน้าหลัก"),
    "guide.first": ("First time — Create workbook", "ครั้งแรก — สร้าง Workbook"),
    "guide.first.1": ("Select XML", "เลือก XML"),
    "guide.first.1.help": ("Export from P6 or MSP.", "ส่งออกจาก P6 หรือ MSP"),
    "guide.first.2": ("Configure and Create", "ตั้งค่าและสร้างไฟล์"),
    "guide.first.2.help": ("Weight / Cutoff / Distribution", "น้ำหนัก / วันตัดรอบ / การกระจายแผน"),
    "guide.first.3": ("Open Excel", "เปิด Excel"),
    "guide.first.3.help": ("Review plan and S-curve.", "ตรวจแผนงานและ S-curve"),
    "guide.cycle": ("Each reporting cycle — Update progress", "แต่ละรอบ — อัปเดตความก้าวหน้า"),
    "guide.cycle.1": ("Enter progress in Excel", "กรอกผลงานใน Excel"),
    "guide.cycle.1.help": ("Use editable cells in main.", "ใช้ช่องที่เปิดให้แก้ไขใน main"),
    "guide.cycle.2": ("F9 and Save", "F9 แล้ว Save"),
    "guide.cycle.2.help": ("Recalculate and save the workbook.", "คำนวณและบันทึกไฟล์"),
    "guide.cycle.3": ("Rebuild when required", "Rebuild เมื่อจำเป็น"),
    "guide.cycle.3.help": ("Select the saved .xlsx and Target.", "เลือกไฟล์ .xlsx ที่บันทึกแล้วและงานที่จะอัปเดต"),
    "guide.rebuild_note": ("Rebuild uses the saved workbook, not a new XML import. Use it to refresh generated snapshots or affected structural data; it is not mandatory after every progress edit. Progress / Payment retain Snapshot and Live options. F9 does not regenerate snapshots or structural BAC.", "Rebuild ใช้ Workbook ที่บันทึกแล้ว ไม่ใช่นำเข้า XML ใหม่ ใช้เมื่ออัปเดตมุมมองที่สร้างไว้หรือข้อมูลโครงสร้างที่เกี่ยวข้อง ไม่ต้องทำหลังกรอกผลงานทุกครั้ง Progress / Payment เลือก Snapshot หรือ Live ได้ F9 ไม่สร้าง Snapshot หรือปรับ BAC เชิงโครงสร้างใหม่"),
    "guide.optional": ("Optional tools: BOQ Mapping • Payment • Earned Value", "เครื่องมือเพิ่มเติม: BOQ Mapping • Payment • Earned Value"),
    "guide.ev_note": ("Earned Value is in Rebuild and uses Live formulas. Ordinary progress edits recalculate with F9 / Save; BAC or monetary source changes require EV refresh.", "Earned Value อยู่ใน Rebuild และใช้สูตร Live การแก้ผลงานปกติคำนวณด้วย F9 / Save หากเปลี่ยน BAC หรือแหล่งมูลค่า ต้องอัปเดต EV"),
    "language.help": ("Choose ENG or THA at the top right. The preference applies on the next application launch. Workbook names, formulas and source fields are unchanged.", "เลือก ENG หรือ THA ที่มุมบนขวา ภาษาที่เลือกมีผลเมื่อเปิดแอปครั้งถัดไป ชื่อชีต สูตร และฟิลด์ต้นทางไม่เปลี่ยน"),
    "language.restart": ("Language saved. It will apply the next time Progress Studio is opened. Your current work remains open.", "บันทึกภาษาแล้ว จะใช้เมื่อเปิด Progress Studio ครั้งถัดไป งานปัจจุบันยังเปิดอยู่"),
    "language.save_failed": ("Could not save language preference: {error}", "บันทึกภาษาที่เลือกไม่ได้: {error}"),
    "error.details": ("The operation could not be completed. Details: {error}", "ดำเนินการไม่สำเร็จ รายละเอียด: {error}"),
    "status.not_ready": ("Not ready — {error}", "ยังไม่พร้อม — {error}"),
    "status.ev_ready": ("Ready • {count:,} activities • {source}", "พร้อม • {count:,} กิจกรรม • {source}"),
    "status.created": ("Created {name}", "สร้างไฟล์แล้ว: {name}"),
}

PAIRS = dict(line.split(" => ", 1) for line in '''Home => หน้าหลัก
Create => สร้างไฟล์
Mapping => จับคู่ BOQ
Payment => งวดงาน
Rebuild => อัปเดต Workbook
Settings => ตั้งค่า
Help / Quick Guide => วิธีใช้
No Amount field selected => ยังไม่ได้เลือกฟิลด์ Amount
Ready => พร้อมใช้งาน
Select an XML schedule file to begin. => เลือกไฟล์แผนงาน XML เพื่อเริ่มต้น
Mapping Workspace => จับคู่ BOQ กับกิจกรรม
Open Project... => เปิดโครงการ...
Recent Projects => โครงการล่าสุด
Save => บันทึก
Save As... => บันทึกเป็น...
Save As => บันทึกเป็น
Exit => ออกจากโปรแกรม
File => ไฟล์
Undo => ย้อนกลับ
Map Selection => จับคู่รายการที่เลือก
Unmap Selection => ยกเลิกการจับคู่ที่เลือก
Edit => แก้ไข
Toggle Sidebar => แสดง/ซ่อนเมนูด้านข้าง
Focus Mapping => ขยายพื้นที่จับคู่ BOQ
View => มุมมอง
Import Workspace => สร้าง Workbook
Payment Workspace => งวดงาน
Rebuild Workspace => อัปเดต Workbook
Tools => เครื่องมือ
About Progress Studio => เกี่ยวกับ Progress Studio
Help => วิธีใช้
Create Progress Workbook => สร้าง Progress Workbook
Open output workbook => เปิด Workbook ผลลัพธ์
Open output folder => เปิดโฟลเดอร์ผลลัพธ์
Select Schedule XML => เลือกแผนงาน XML
Running => กำลังทำงาน
Starting pipeline... => กำลังเริ่มสร้างไฟล์...
Completed => เสร็จสมบูรณ์
Progress workbook is ready. => Progress Workbook พร้อมใช้งาน
Failed => ไม่สำเร็จ
Pipeline stopped. Review the activity log. => หยุดการทำงาน กรุณาดูรายละเอียดในบันทึกการทำงาน
Progress Studio => Progress Studio
Financial Forecast => Financial Forecast
Wait for the finance operation to finish before closing. => กรุณารองาน Finance เสร็จก่อนปิดโปรแกรม
Input selected. Review options and create the workbook. => เลือกไฟล์แล้ว ตรวจตัวเลือกและสร้าง Workbook
Working... => กำลังทำงาน...
Export Mapped Workbook => ส่งออก Workbook ที่จับคู่แล้ว
Go to Mapping => ไปหน้าจับคู่ BOQ
Activity Log => บันทึกการทำงาน
Schedule XML => แผนงาน XML
Browse... => เลือกไฟล์...
Weekly cutoff day => วันตัดรอบรายสัปดาห์
Weight basis => ฐานน้ำหนัก
Select Amount field / Preview... => เลือกฟิลด์ Amount / ดูตัวอย่าง...
Plan distribution => การกระจายแผน
XML Amount field => ฟิลด์ Amount ใน XML
Invalid input => ข้อมูลไม่ถูกต้อง
Open failed => เปิดไม่สำเร็จ
No Progress workbook loaded => ยังไม่ได้โหลด Progress Workbook
No BOQ workbook loaded => ยังไม่ได้โหลด BOQ Workbook
Load both workbooks to begin mapping. => โหลด Workbook ทั้งสองไฟล์เพื่อเริ่มจับคู่
Mapped 0.00 / 0.00 | Remaining 0.00 | Items 0/0 => จับคู่ 0.00 / 0.00 | คงเหลือ 0.00 | รายการ 0/0
Rows 0-0 of 0 => แถว 0-0 จาก 0
Selected 0 items | 0.00 => เลือก 0 รายการ | 0.00
Select a BOQ item to view all mapped activities. => เลือกรายการ BOQ เพื่อดูกิจกรรมที่จับคู่
Project: unsaved => โครงการ: ยังไม่บันทึก
No BOQ worksheet loaded => ยังไม่ได้โหลดชีต BOQ
Mapping Inputs => ข้อมูลสำหรับจับคู่
Load selected sheet => โหลดชีตที่เลือก
Arrange => จัดลำดับ
Move Up => เลื่อนขึ้น
Move Down => เลื่อนลง
Indent => ลดระดับ
Outdent => เพิ่มระดับ
Move to WBS... => ย้ายไป WBS...
Undo tree edit => ย้อนการแก้โครงสร้าง
Redo tree edit => ทำซ้ำการแก้โครงสร้าง
Tree View => มุมมองโครงสร้าง
Expand all => ขยายทั้งหมด
Collapse all => ยุบทั้งหมด
Select edited Progress workbook => เลือก Progress Workbook ที่แก้ไขแล้ว
Session: not saved => งานปัจจุบัน: ยังไม่บันทึก
Select Progress workbook => เลือก Progress Workbook
Select BOQ workbook => เลือก BOQ Workbook
Add WBS => เพิ่ม WBS
WBS code: => รหัส WBS:
WBS name: => ชื่อ WBS:
Add Activity => เพิ่มกิจกรรม
Activity ID (must be unique): => Activity ID (ต้องไม่ซ้ำ):
Activity name: => ชื่อกิจกรรม:
Name: => ชื่อ:
Move progress node => ย้ายรายการแผนงาน
Amount Mapping => จับคู่มูลค่า
Save Progress Studio project => บันทึกโครงการ Progress Studio
Open Progress Studio project => เปิดโครงการ Progress Studio
Export mapped Progress workbook => ส่งออก Progress Workbook ที่จับคู่แล้ว
Load a BOQ workbook first. => กรุณาโหลด BOQ Workbook ก่อน
Select a BOQ worksheet. => กรุณาเลือกชีต BOQ
Progress tree => โครงสร้างแผนงาน
Load a Progress workbook first. => กรุณาโหลด Progress Workbook ก่อน
Select a WBS first. => กรุณาเลือก WBS ก่อน
Select a WBS or Activity to edit. => เลือก WBS หรือกิจกรรมที่จะแก้ไข
Select a WBS or Activity to delete. => เลือก WBS หรือกิจกรรมที่จะลบ
Delete progress node => ลบรายการแผนงาน
Select a WBS or Activity to move. => เลือก WBS หรือกิจกรรมที่จะย้าย
No destination WBS is available. => ไม่มี WBS ปลายทาง
Nothing to undo. => ไม่มีรายการให้ย้อนกลับ
Clear every mapping? You can use Undo immediately after this command. => ล้างการจับคู่ทั้งหมดหรือไม่? สามารถกดย้อนกลับได้ทันทีหลังคำสั่งนี้
Project: waiting for both workbooks => โครงการ: รอ Workbook ทั้งสองไฟล์
Auto-saved => บันทึกอัตโนมัติแล้ว
No recent projects were found. => ไม่พบโครงการล่าสุด
Export partial mapping? => ส่งออกการจับคู่บางส่วนหรือไม่?
Workbook Inputs => ไฟล์ Workbook ต้นทาง
Progress workbook => Progress Workbook
Load Progress... => โหลด Progress...
BOQ workbook => BOQ Workbook
Load BOQ... => โหลด BOQ...
BOQ worksheet => ชีต BOQ
Progress Activities => กิจกรรมแผนงาน
Delete => ลบ
BOQ Items => รายการ BOQ
WBS-2 => WBS-2
WBS-3 => WBS-3
Select page => เลือกทั้งหน้า
Select all filtered => เลือกทั้งหมดที่กรอง
Clear selection => ยกเลิกการเลือก
Mapped activities => กิจกรรมที่จับคู่
Share => สัดส่วน
Map => จับคู่
Unmap => ยกเลิกจับคู่
Clear all => ล้างทั้งหมด
Share applies to every selected BOQ item. => สัดส่วนนี้ใช้กับทุกรายการ BOQ ที่เลือก
Search => ค้นหา
Clear => ล้าง
Previous => ก่อนหน้า
Next => ถัดไป
Move => ย้าย
Cancel => ยกเลิก
Project: auto-save failed => โครงการ: บันทึกอัตโนมัติไม่สำเร็จ
Select a project to continue: => เลือกโครงการเพื่อทำงานต่อ:
Open => เปิด
Relink workbook => เชื่อมไฟล์ Workbook ใหม่
Export mapped workbook => ส่งออก Workbook ที่จับคู่แล้ว
Export complete => ส่งออกสำเร็จ
Select XML Amount field => เลือกฟิลด์ Amount ใน XML
Use selected field => ใช้ฟิลด์ที่เลือก
Select a numeric custom field. Values become monetary weights; milestones remain zero. => เลือกฟิลด์ตัวเลขเพื่อใช้เป็นน้ำหนักตามมูลค่า Milestone ยังคงมีน้ำหนักเป็นศูนย์
Select an exported Progress Studio workbook. => เลือก Workbook ที่ส่งออกจาก Progress Studio
Default is calculated from Project Start / Finish. => ค่าเริ่มต้นคำนวณจากวันเริ่มและสิ้นสุดโครงการ
Prepare or reconcile the persistent Payment Input sheet. => เตรียมหรือปรับข้อมูลในชีต Payment Input
Build Payment-Breakdown from repeated exact Activity Names in main. => สร้าง Payment-Breakdown จากกิจกรรมชื่อเหมือนกันใน main
Prepare Payment Input => เตรียม Payment Input
Open Result => เปิดผลลัพธ์
Build Payment Breakdown => สร้าง Payment Breakdown
Select Progress Studio workbook => เลือก Progress Studio Workbook
Save workbook with Payment Input => บันทึก Workbook พร้อม Payment Input
Preparing Payment Input... => กำลังเตรียม Payment Input...
Payment Input preparation failed. => เตรียม Payment Input ไม่สำเร็จ
Save workbook with Payment Breakdown => บันทึก Workbook พร้อม Payment Breakdown
Building Payment Breakdown... => กำลังสร้าง Payment Breakdown...
Payment Breakdown build failed. => สร้าง Payment Breakdown ไม่สำเร็จ
Select a valid workbook first. => กรุณาเลือก Workbook ที่ถูกต้องก่อน
Payment periods must be between 1 and 120. => จำนวนงวดต้องอยู่ระหว่าง 1 ถึง 120
Prepare Payment Input or derive Payment-Breakdown here. Use Rebuild when you want to regenerate Payment lines. => เตรียม Payment Input หรือสร้าง Payment-Breakdown ที่นี่ ใช้ Rebuild เมื่อต้องการสร้างเส้น Payment ใหม่
Workbook => ไฟล์ Workbook
Select the workbook that will receive Payment Input or a derived Payment-Breakdown snapshot. => เลือก Workbook ที่จะเพิ่ม Payment Input หรือผลสรุป Payment-Breakdown
Existing user percentages are preserved by Activity ID. New Activities receive suggested fake requirements. Payment Date is not an input. => รักษาเปอร์เซ็นต์เดิมตาม Activity ID กิจกรรมใหม่ได้ค่าแนะนำเบื้องต้น โดยไม่ต้องกรอก Payment Date
Payment periods => จำนวนงวดงาน
Payment Breakdown => สรุปผลงานงวดงาน
Derive repeated exact Activity Names from current main. Each source Activity keeps its own progress first; the combined row is Amount-weighted. => รวมกิจกรรมชื่อเหมือนกันจาก main โดยแต่ละกิจกรรมใช้ผลงานของตนเอง แล้วถ่วงน้ำหนักแถวรวมด้วย Amount
Review the period count before preparing. => ตรวจจำนวนงวดก่อนเตรียมข้อมูล
Payment periods must be a whole number. => จำนวนงวดต้องเป็นจำนวนเต็ม
Select a workbook to analyze. => เลือก Workbook เพื่อตรวจสอบ
main is preserved and used as the source of truth. => รักษาข้อมูลใน main และใช้เป็นข้อมูลต้นทาง
Select a workbook to check Earned Value readiness. => เลือก Workbook เพื่อตรวจความพร้อมของ Earned Value
Select EV monetary source. Activity Amount uses Allocated Contract Value. => เลือกแหล่งมูลค่า EV โดย Activity Amount ใช้มูลค่าสัญญาที่จัดสรรให้กิจกรรม
Progress => ความก้าวหน้า
Prepare monetary inputs => เตรียมข้อมูลมูลค่า
Select workbook to rebuild => เลือก Workbook ที่จะอัปเดต
Save rebuilt workbook => บันทึก Workbook ที่อัปเดต
Prepare EV monetary inputs => เตรียมข้อมูลมูลค่า EV
Earned Value => Earned Value
Open the new workbook and fill EV Monetary Inputs with allocated Contract Values. Mark milestones and enter their dates. Save, select this workbook, and refresh EV. => เปิด Workbook ใหม่ กรอกมูลค่าสัญญาที่จัดสรรใน EV Monetary Inputs ระบุ Milestone และวันที่ แล้วบันทึก เลือกไฟล์นี้และอัปเดต EV
Save Earned Value workbook => บันทึก Workbook Earned Value
Generating Earned Value view... => กำลังสร้างมุมมอง Earned Value...
Rebuild failed. => อัปเดต Workbook ไม่สำเร็จ
Earned Value generation failed. => สร้าง Earned Value ไม่สำเร็จ
Live Payment uses the saved Payment Input and progress data. => Live Payment ใช้ข้อมูล Payment Input และผลงานที่บันทึกไว้
Payment rebuild replaces Payment only. Progress, monthly and dashboard sheets are preserved. => อัปเดตเฉพาะ Payment โดยรักษาชีต Progress รายเดือน และ Dashboard
Select a workbook first. => กรุณาเลือก Workbook ก่อน
Select an EV-ready workbook first. => กรุณาเลือก Workbook ที่พร้อมสร้าง EV ก่อน
Rebuild Workbook => อัปเดต Workbook
Rebuild generated views from the workbook itself. No Progress Studio session, BOQ file, or XML source is required. => อัปเดตมุมมองจาก Workbook โดยตรง ไม่ต้องใช้ session, ไฟล์ BOQ หรือ XML ต้นฉบับ
Select the saved Excel workbook containing your latest progress edits. => เลือกไฟล์ Excel ที่บันทึกผลงานล่าสุดแล้ว
Output Mode => รูปแบบผลลัพธ์
Snapshot Workbook => Workbook แบบ Snapshot
Refresh generated views from saved workbook edits. => อัปเดตมุมมองจากข้อมูลที่แก้ไขและบันทึกไว้
Live Workbook => Workbook แบบ Live
Keep supported views linked to Excel inputs. Use F9 / Save to recalculate. => มุมมองที่รองรับเชื่อมกับข้อมูล Excel ใช้ F9 / Save เพื่อคำนวณ
Target => งานที่จะอัปเดต
Refresh progress, monthly reporting and Dashboard views. => อัปเดตความก้าวหน้า รายงานรายเดือน และ Dashboard
Refresh Payment lines from main and Payment Input. => อัปเดตเส้น Payment จาก main และ Payment Input
Earned Value — Live => Earned Value — Live
Generate / Refresh the Earned Value view from current main progress and the selected monetary source. BAC changes require EV refresh. => สร้างหรืออัปเดต Earned Value จากผลงานใน main และแหล่งมูลค่าที่เลือก หาก BAC เปลี่ยนต้องอัปเดต EV
Build => สร้าง / อัปเดต
Check the selected monetary source and resolve the reported input issues before generating EV. => ตรวจแหล่งมูลค่าที่เลือกและแก้ข้อมูลตามที่แจ้งก่อนสร้าง EV
Generate / Refresh EV => สร้าง / อัปเดต EV
Activity Amount => Activity Amount
BOQ Mapping => BOQ Mapping
Equal => เท่ากัน
Duration => ตามระยะเวลา
Amount => ตามมูลค่า
'''.strip().splitlines())

PAIRS.update({
    "No matching activities": "ไม่พบกิจกรรมที่ตรงกับการค้นหา",
    "No matching BOQ items": "ไม่พบรายการ BOQ ที่ตรงกับการค้นหา",
    "Not mapped": "ยังไม่จับคู่", "Allocated": "จัดสรรแล้ว", "Remaining %": "% คงเหลือ",
    "Mapped To": "จับคู่กับ", "Activity ID / WBS": "Activity ID / WBS",
    "Activity": "กิจกรรม", "XML value (unrounded)": "ค่า XML (ไม่ปัดเศษ)",
    "Weight (display)": "น้ำหนัก (แสดงผล)", "Validation": "ผลตรวจสอบ",
    "Generating workbook...": "กำลังสร้าง Workbook...", "Workbook exported": "ส่งออก Workbook แล้ว",
    "Generating Workbook": "กำลังสร้าง Workbook",
    "Progress Studio is rebuilding the workbook from the working tree.": "Progress Studio กำลังสร้าง Workbook จากโครงสร้างงานปัจจุบัน",
    "Starting...": "กำลังเริ่มต้น...",
    "Read working schedule": "อ่านแผนงานปัจจุบัน",
    "Build main schedule": "สร้างแผนงานหลัก",
    "Build timescale": "สร้างช่วงเวลา",
    "Apply amount mapping": "กำหนดมูลค่าที่จัดสรร",
    "Build progress sheets + Dashboard": "สร้างชีตความก้าวหน้าและ Dashboard",
    "Finalize workbook": "จัดเตรียม Workbook ขั้นสุดท้าย",
    "Choose a field to preview.": "เลือกฟิลด์เพื่อดูตัวอย่าง",
    "No declared numeric activity/task custom fields were found in this XML.": "ไม่พบฟิลด์ตัวเลขแบบกำหนดเองของกิจกรรมใน XML นี้",
    "Import Schedule XML": "นำเข้าแผนงาน XML",
    "Prepare plan / actual schedule": "เตรียมแผนและผลงานจริง",
    "Build weekly timescale": "สร้างช่วงเวลารายสัปดาห์",
    "Build amount mapping": "กำหนดน้ำหนักกิจกรรม",
    "Build progress workbook": "สร้าง Progress Workbook",
    "Generate plan distribution": "กระจายแผนงาน",
    "Build OKD sheets": "สร้างชีตประกอบ",
    "Build monthly main view": "สร้างมุมมองรายเดือน",
    "Output created:\n{value1}": "สร้างผลลัพธ์แล้ว:\n{value1}",
    "Step {value1}/{value2}: {value3}": "ขั้นตอน {value1}/{value2}: {value3}",
    "Progress Studio {value1}": "Progress Studio {value1}",
    "Completed step {value1} of {value2}": "เสร็จขั้นตอน {value1} จาก {value2}",
    "Rows {value1}-{value2} of {value3} | Page {value4}/{value5}": "แถว {value1}-{value2} จาก {value3} | หน้า {value4}/{value5}",
    "Selected {value1:,} items | {value2:,.2f}": "เลือก {value1:,} รายการ | {value2:,.2f}",
    "{value1} {value2:,} BOQ items for {value3}?\nSelected amount: {value4:,.2f}": "{value1} BOQ {value2:,} รายการสำหรับ {value3}?\nมูลค่าที่เลือก: {value4:,.2f}",
    "Mapped {value1:,.2f} / {value2:,.2f} | Remaining {value3:,.2f} | Items {value4}/{value5}": "จับคู่ {value1:,.2f} / {value2:,.2f} | คงเหลือ {value3:,.2f} | รายการ {value4}/{value5}",
    "Project: {value1} (saved)": "โครงการ: {value1} (บันทึกแล้ว)",
    "Delete {value1}?\n\nChild nodes will also be removed from the working tree. The source workbook will not be overwritten.": "ลบ {value1}?\n\nรายการย่อยจะถูกลบจากโครงสร้างงานด้วย แต่ไม่เขียนทับ Workbook ต้นฉบับ",
    "Project saved:\n{value1}": "บันทึกโครงการแล้ว:\n{value1}",
    "Project: {value1} (loaded)": "โครงการ: {value1} (โหลดแล้ว)",
    "Move {value1} — {value2} under:": "ย้าย {value1} — {value2} ไปใต้:",
    "Auto-save failed:\n{value1}": "บันทึกอัตโนมัติไม่สำเร็จ:\n{value1}",
    "{value1} workbook cannot be verified at its saved location.\n\nSaved file: {value2}\n\nThis legacy project does not contain an embedded workbook copy.\nBrowse for the moved or renamed workbook?": "ตรวจสอบ Workbook {value1} ที่เดิมไม่ได้\n\nไฟล์เดิม: {value2}\n\nโครงการรุ่นเก่านี้ไม่มีสำเนา Workbook ฝังอยู่\nต้องการเลือกไฟล์ที่ย้ายหรือเปลี่ยนชื่อหรือไม่?",
    "Mapped workbook created:\n{value1}\n\nAmount rows updated: {value2}\nMapping rows written: {value3}\n\n{value4}{value5}": "สร้าง Workbook ที่จับคู่แล้ว:\n{value1}\n\nแถว Amount ที่อัปเดต: {value2}\nแถว Mapping ที่บันทึก: {value3}\n\n{value4}{value5}",
    "Ready • main found • {value1:,} activities": "พร้อม • พบ main • {value1:,} กิจกรรม",
    "Created {value1} • {value2} periods • {value3:,} activities • {value4:,} preserved": "สร้าง {value1} • {value2} งวด • {value3:,} กิจกรรม • รักษาข้อมูลเดิม {value4:,}",
    "Created {value1} • {value2:,} derived activities • {value3:,} eligible source activities • {value4:,} skipped": "สร้าง {value1} • สรุป {value2:,} กิจกรรม • ต้นทางที่ใช้ {value3:,} กิจกรรม • ข้าม {value4:,}",
    "Existing Payment Input • {value1} periods • {value2:,} requirements.": "พบ Payment Input • {value1} งวด • {value2:,} รายการ",
    "Not ready — {value1}": "ยังไม่พร้อม — {value1}",
    "Default {value1} periods from {value2:%d-%b-%y} to {value3:%d-%b-%y}.": "ค่าเริ่มต้น {value1} งวด ตั้งแต่ {value2:%d-%b-%y} ถึง {value3:%d-%b-%y}",
    "Could not open workbook:\n{value1}": "เปิด Workbook ไม่ได้:\n{value1}",
    "Ready • main found • {value1:,} activities • {value2}": "พร้อม • พบ main • {value1:,} กิจกรรม • {value2}",
    "Ready • {value1:,} activities • {value2}": "พร้อม • {value1:,} กิจกรรม • {value2}",
    "Progress rebuild will replace {value1} generated sheets ({value2} currently present). main is preserved.": "อัปเดตความก้าวหน้าจะแทนที่ชีตผลลัพธ์ {value1} ชีต (ปัจจุบันมี {value2}) โดยรักษา main",
    "Name": "ชื่อ", "Description": "รายละเอียด", "Status": "สถานะ", "Unit": "หน่วย",
    "Quantity": "ปริมาณ", "Rate": "ราคา", "Remaining": "คงเหลือ", "Mapped": "จับคู่แล้ว",
    "Activity ID": "Activity ID", "WBS": "WBS", "All": "ทั้งหมด",
    "Wait for the current operation to finish before closing.": "กรุณารอให้งานปัจจุบันเสร็จก่อนปิดโปรแกรม",
})

# BU-1 review workflow; source workbook labels remain untranslated.
GUIDE.update({
    'boq_update.title': ('Update BOQ Amounts...', 'อัปเดตยอดเงิน BOQ...'),
    'boq_update.open_first': ('Open or save a Mapping project with both workbooks first.', 'กรุณาเปิดหรือบันทึกโปรเจกต์ Mapping ที่มี Workbook ทั้งสองก่อน'),
    'boq_update.prerequisite': ('Recalculate and Save the updated BOQ in Excel before selecting it. Only positive-to-positive Amount changes are supported. Saved formula results may be used, but their freshness cannot be verified independently.', 'กรุณาคำนวณสูตรใหม่และ Save BOQ ใน Excel ก่อนเลือกไฟล์ รองรับเฉพาะยอดบวกเปลี่ยนเป็นยอดบวก ใช้ผลสูตรที่บันทึกไว้ได้ แต่โปรแกรมยืนยันความเป็นปัจจุบันของผลสูตรไม่ได้'),
    'boq_update.source': ('Updated BOQ: {file}\nWorksheet: {sheet}', 'BOQ ใหม่: {file}\nชีต: {sheet}'),
    'boq_update.summary': ('Changed: {changed} | Unchanged: {unchanged} | Mapped: {mapped} | Unmapped: {unmapped}\nBOQ total: {old:,.2f} → {new:,.2f}\nMapped total: {old_mapped:,.2f} → {new_mapped:,.2f}', 'เปลี่ยน: {changed} | คงเดิม: {unchanged} | จับคู่แล้ว: {mapped} | ยังไม่จับคู่: {unmapped}\nยอด BOQ: {old:,.2f} → {new:,.2f}\nยอดที่จับคู่: {old_mapped:,.2f} → {new_mapped:,.2f}'),
    'boq_update.formulas': ('Amount formula cells — previous: {old}, updated: {new}. Values are saved Excel results, not recalculated here. Recalculate and Save in Excel first; cache freshness cannot be guaranteed.', 'เซลล์สูตร Amount — เดิม: {old}, ใหม่: {new} ใช้ผลลัพธ์ที่ Excel บันทึกไว้ โปรแกรมไม่ได้คำนวณสูตรใหม่ ต้องคำนวณและ Save ใน Excel ก่อน และไม่สามารถยืนยันความเป็นปัจจุบันของผลสูตรได้'),
    'boq_update.items': ('BOQ changes', 'รายการ BOQ ที่เปลี่ยน'),
    'boq_update.activities': ('Activity impacts', 'ผลกระทบต่อกิจกรรม'),
    'boq_update.identity': ('Item / Activity', 'รายการ / กิจกรรม'),
    'boq_update.old': ('Previous', 'เดิม'),
    'boq_update.new': ('Updated', 'ใหม่'),
    'boq_update.delta': ('Difference', 'ผลต่าง'),
    'boq_update.apply': ('Apply and Save', 'ยืนยันและบันทึก'),
    'boq_update.save_notice': ('Apply saves this project and creates a recovery copy beside it. Existing exported workbooks and XML remain unchanged. Cancel leaves this project unchanged.', 'เมื่อยืนยัน โปรแกรมจะบันทึกโปรเจกต์และสร้างสำเนากู้คืนไว้ข้างไฟล์เดิม Workbook และ XML ที่เคยส่งออกจะไม่เปลี่ยน กดยกเลิกเพื่อคงโปรเจกต์เดิม'),
    'boq_update.success': ('BOQ updated and project saved. Mapping shares are preserved. Export a new workbook to use the revised amounts.\n\nRecovery copy:\n{backup}', 'อัปเดต BOQ และบันทึกโปรเจกต์แล้ว รักษาสัดส่วน Mapping เดิม ให้ส่งออก Workbook ใหม่เพื่อใช้ยอดที่แก้ไข\n\nสำเนากู้คืน:\n{backup}'),
    'boq_update.failed': ('BOQ update was not applied. Your previous project remains available.\n\n{error}', 'ไม่ได้อัปเดต BOQ โปรเจกต์เดิมยังคงอยู่\n\n{error}'),
    'boq_update.display_failed': ('BOQ update was saved, but the view could not refresh. Reopen this project.\n\n{error}', 'บันทึก BOQ ใหม่แล้ว แต่แสดงผลใหม่ไม่สำเร็จ กรุณาเปิดโปรเจกต์นี้อีกครั้ง\n\n{error}'),
})

# XW-2 Desktop XML writeback resources.
GUIDE.update({'xw.title': ('Export Amounts to P6 XML...', 'ส่งออก Amount ไปยัง P6 XML...'),
 'xw.help': ('Choose a saved Workbook and target P6 XML. After BOQ Mapping, first Export Mapped Workbook and '
             'select that output. No Project Session is used.',
             'เลือก Workbook ที่บันทึกแล้วและ P6 XML เป้าหมาย หากแก้ผ่าน BOQ Mapping ให้ Export Mapped '
             'Workbook ก่อนแล้วเลือกไฟล์ผลลัพธ์นี้ ไม่ใช้ข้อมูลจาก Project Session'),
 'xw.workbook': ('Saved Workbook', 'Workbook ที่บันทึกแล้ว'),
 'xw.target': ('Target P6 XML', 'P6 XML เป้าหมาย'),
 'xw.field': ('Activity Amount field', 'ฟิลด์มูลค่ากิจกรรม'),
 'xw.field_details': ('Field details', 'รายละเอียดฟิลด์'),
 'xw.monetary': ('I confirm these main Activity Amounts are monetary values.',
                 'ยืนยันว่า Amount ของกิจกรรมใน main เป็นมูลค่าเงิน'),
 'xw.formula_confirm': ('I recalculated all formulas in Excel and saved this Workbook before this review.',
                        'ฉันคำนวณสูตรทั้งหมดใน Excel และบันทึก Workbook นี้ก่อนตรวจสอบแล้ว'),
 'xw.start': ('Select both input files to discover available fields.',
              'เลือกไฟล์ต้นทางทั้งสองเพื่อค้นหาฟิลด์'),
 'xw.changed': ('Review required. Previous review is no longer approved for export.',
                'ต้องตรวจสอบใหม่ ผลตรวจเดิมใช้ส่งออกไม่ได้แล้ว'),
 'xw.id': ('Activity ID', 'รหัสกิจกรรม'),
 'xw.before': ('Existing XML Amount', 'Amount เดิมใน XML'),
 'xw.after': ('Proposed XML Amount', 'Amount ที่จะใช้ใน XML'),
 'xw.state': ('Status', 'สถานะ'),
 'xw.review': ('Review Amounts', 'ตรวจสอบ Amount'),
 'xw.export': ('Export XML...', 'ส่งออก XML...'),
 'xw.save': ('Save as a NEW XML file (existing files cannot be replaced)',
             'บันทึกเป็น XML ไฟล์ใหม่ (แทนที่ไฟล์เดิมไม่ได้)'),
 'xw.cancel_work': ('Request cancellation', 'ขอยกเลิกการทำงาน'),
 'xw.assessing': ('Reading and assessing files...', 'กำลังอ่านและตรวจสอบไฟล์...'),
 'xw.exporting': ('Validating reviewed inputs and exporting...', 'กำลังตรวจต้นทางตามผล review และส่งออก...'),
 'xw.cancelled': ('Export cancelled; no output was published.',
                  'ยกเลิกการส่งออกแล้ว ไม่มีไฟล์ผลลัพธ์ถูกเผยแพร่'),
 'xw.review_cancelled': ('Assessment discarded. No export was requested.',
                         'ยกเลิกผลตรวจแล้ว ไม่มีการสั่งส่งออก'),
 'xw.cancelling': ('Cancellation requested. Waiting for the actual result; a completed export will still be '
                   'reported. Close again after completion.',
                   'ขอยกเลิกแล้ว กำลังรอผลจริง หากส่งออกสำเร็จแล้วจะแสดงผลสำเร็จ '
                   'กดปิดอีกครั้งเมื่อทำงานเสร็จ'),
 'xw.failed': ('Operation blocked or failed. Review again before exporting.',
               'ดำเนินการไม่ได้หรือผิดพลาด ต้องตรวจสอบใหม่ก่อนส่งออก'),
 'xw.recovery': ('Resolve the diagnostic above. Check source files, field selection and confirmations; '
                 'recalculate and save in Excel if needed. For output errors, choose a new filename in an '
                 'existing writable folder. Review again. Original inputs are not overwritten.',
                 'แก้ตามรายละเอียดด้านบน ตรวจไฟล์ต้นทาง ฟิลด์และการยืนยัน หากจำเป็นให้คำนวณและบันทึกใน Excel '
                 'หากผิดพลาดที่ปลายทาง ให้เลือกชื่อใหม่ในโฟลเดอร์ที่มีอยู่และเขียนได้ แล้วตรวจสอบใหม่ '
                 'ไฟล์ต้นทางไม่ถูกเขียนทับ'),
 'xw.success': ('XML exported: {path}', 'ส่งออก XML แล้ว: {path}'),
 'xw.p6_notice': ('XML generation is complete, not a Primavera P6 import. Import and verify the new file in '
                  'P6 separately.',
                  'การสร้าง XML เสร็จแล้ว ยังไม่ได้ Import เข้า Primavera P6 ให้นำไฟล์ใหม่เข้า P6 '
                  'และตรวจสอบแยกต่างหาก'),
 'xw.create': ('Create new Progress Studio Amount — Activity / Cost',
               'สร้าง Progress Studio Amount ใหม่ — Activity / Cost'),
 'xw.choose': ('No field selected', 'ยังไม่ได้เลือกฟิลด์'),
 'xw.discovery': ('Fields discovered. Explicitly choose a field, confirm monetary intent, then Review '
                  'Amounts. Discovery is not export approval.',
                  'ค้นหาฟิลด์แล้ว ให้เลือกฟิลด์ ยืนยันมูลค่าเงิน แล้วตรวจสอบ Amount '
                  'ผลค้นหานี้ยังใช้ส่งออกไม่ได้'),
 'xw.valid': ('Review ready. Inspect rows, totals and warnings before Export XML.',
              'ผลตรวจพร้อมแล้ว ตรวจรายการ ยอดรวมและคำเตือนก่อนส่งออก XML'),
 'xw.blocked': ('Blocked: diagnostic subtotals only; no partial export is allowed.',
                'ยังส่งออกไม่ได้ ยอดรวมเป็นข้อมูลตรวจปัญหาเท่านั้น ไม่อนุญาตให้ส่งออกบางส่วน'),
 'xw.new_field': ('This export creates a NEW Progress Studio Amount Activity Cost field. See Field details '
                  'for its proposed identity.',
                  'การส่งออกนี้จะสร้างฟิลด์ Progress Studio Amount ชนิด Activity Cost ใหม่ '
                  'ดูรหัสที่เสนอในรายละเอียดฟิลด์'),
 'xw.no_changes': ('No Amount replacements. Export is still available as an explicitly requested copy; any '
                   'proposed new field is still created.',
                   'ไม่มี Amount ที่ต้องแทนที่ ยังส่งออกเป็นสำเนาตามที่สั่งได้ หากเสนอสร้างฟิลด์ใหม่ '
                   'ฟิลด์นั้นจะถูกสร้าง'),
 'xw.blockers': ('Blockers (engine diagnostics):', 'ข้อขัดข้อง (รายละเอียดจาก engine):'),
 'xw.warnings': ('Warnings (engine diagnostics):', 'คำเตือน (รายละเอียดจาก engine):'),
 'xw.totals_notice': ('Totals cover matched ordinary Activities only, not Project BAC or Contract Value. No '
                      'currency is assumed. Stored digits are shown without rounding. Formula caches cannot '
                      'independently be certified current. Select a row for full values. Target-only fields '
                      'are not assessed or changed.',
                      'ยอดรวมครอบคลุมกิจกรรมทั่วไปที่จับคู่ได้เท่านั้น ไม่ใช่ Project BAC หรือ Contract '
                      'Value ไม่กำหนดสกุลเงินเอง แสดงตัวเลขที่บันทึกโดยไม่ปัดเศษ '
                      'ไม่สามารถรับรองความสดของผลสูตรได้ เลือกแถวเพื่อดูค่าเต็ม '
                      'ฟิลด์ของกิจกรรมที่อยู่เฉพาะใน XML ไม่ถูกตรวจหรือแก้ไข'),
 'xw.details_notice': ('Field numbers distinguish candidates in this file; they do not imply equivalence. '
                       'Technical identities are shown here only. Review each candidate to inspect existing '
                       'values. The engine validates compatibility.',
                       'เลขลำดับใช้แยกฟิลด์ในไฟล์นี้ ไม่ได้ยืนยันว่าเป็นฟิลด์เดียวกัน '
                       'รหัสภายในแสดงเฉพาะรายละเอียดนี้ ตรวจแต่ละฟิลด์เพื่อดูค่าเดิม engine '
                       'เป็นผู้ตรวจความเข้ากันได้'),
 'xw.missing': ('Missing', 'ไม่มีค่า'),
 'xw.not_assessed': ('Not assessed', 'ไม่ได้ตรวจค่า'),
 'xw.replace': ('Replace', 'แทนที่'),
 'xw.unchanged': ('Unchanged ordinary', 'กิจกรรมทั่วไปไม่เปลี่ยน'),
 'xw.preserve_milestone': ('Preserved milestone', 'คงค่า Milestone'),
 'xw.target_only': ('Target only — unchanged', 'มีเฉพาะใน XML — ไม่เปลี่ยน'),
 'xw.summary': ('Project ID: {project} | Field: {field}\n'
                'Source: {source} | Matched rows: {matched} | Replacements: {replaced} | Unchanged ordinary: '
                '{unchanged} | Preserved milestones: {milestones}\n'
                'Target only: {other} | Ordinary zeros: {zeros} | Formula rows: {formulas}\n'
                'Matched ordinary total: known before {before} (missing: {missing}) → proposed {after}',
                'รหัสโครงการ: {project} | ฟิลด์: {field}\n'
                'ต้นทาง: {source} | แถวจับคู่: {matched} | แทนที่: {replaced} | ทั่วไปไม่เปลี่ยน: '
                '{unchanged} | คง Milestone: {milestones}\n'
                'เฉพาะ XML: {other} | ทั่วไปค่าศูนย์: {zeros} | แถวสูตร: {formulas}\n'
                'ยอดรวมทั่วไปที่จับคู่: ค่าเดิมที่ทราบ {before} (ไม่มีค่า: {missing}) → ค่าเสนอ {after}'),
 'xw.guide': ('Export money to P6: Tools > Export Amounts to P6 XML. Select the saved Workbook (after Export '
              'Mapped Workbook if applicable) and target XML, choose a Cost field or reviewed creation, '
              'confirm money and formula recalculation/Save, Review, then Export to a new file. Inputs and '
              'existing files are never overwritten. Import into P6 separately.',
              'ส่งมูลค่าเข้า P6: Tools > ส่งออก Amount ไปยัง P6 XML เลือก Workbook ที่บันทึกแล้ว (หลัง '
              'Export Mapped Workbook หากใช้ Mapping) และ XML เป้าหมาย เลือกฟิลด์ Cost หรือสร้างใหม่ '
              'ยืนยันมูลค่าเงินและการคำนวณสูตร/Save ตรวจสอบแล้วส่งออกเป็นไฟล์ใหม่ '
              'ไม่เขียนทับต้นทางหรือไฟล์ที่มีอยู่ ให้นำเข้า P6 แยกต่างหาก')})
GUIDE["xw.close"] = ("Close", "ปิด")

GUIDE.update({'bp2.0': ('Export BOQ Payment Workbook', 'ส่งออก BOQ Payment Workbook'), 'bp2.1': ('Select saved sources. Save current Excel edits before Review.', 'เลือกไฟล์ต้นทางที่บันทึกแล้ว บันทึกการแก้ไข Excel ก่อนตรวจสอบ'), 'bp2.2': ('Saved Project Session', 'Project Session ที่บันทึกแล้ว'), 'bp2.3': ('Current Payment Workbook', 'Payment Workbook ปัจจุบัน'), 'bp2.4': ('Compatible BOQ (optional)', 'BOQ ที่เข้ากันได้ (ไม่บังคับ)'), 'bp2.5': ('I acknowledge the reviewed source revision differences.', 'ยืนยันรับทราบความแตกต่างของรุ่นข้อมูลต้นทางที่ตรวจสอบแล้ว'), 'bp2.6': ('Review sources and diagnostics', 'ตรวจสอบต้นทางและข้อวินิจฉัย'), 'bp2.7': ('Export new .xlsx', 'ส่งออก .xlsx ใหม่'), 'bp2.8': ('Reviewing sources...', 'กำลังตรวจสอบต้นทาง...'), 'bp2.9': ('Building and validating workbook...', 'กำลังสร้างและตรวจสอบ Workbook...'), 'bp2.10': ('No source files were written. Review again before retrying.', 'ไม่มีการเขียนไฟล์ต้นทาง กรุณาตรวจสอบอีกครั้งก่อนลองใหม่'), 'bp2.11': ('Open the report in Excel and press F9 before reading/printing. Sources unchanged.', 'เปิดรายงานใน Excel และกด F9 ก่อนอ่านหรือพิมพ์ ไฟล์ต้นทางไม่เปลี่ยนแปลง'), 'bp2.12': ('Review complete. Read diagnostics before export.', 'ตรวจสอบเสร็จแล้ว อ่านข้อวินิจฉัยก่อนส่งออก'), 'bp2.13': ('Cancellation requested; waiting for safe completion.', 'รับคำขอยกเลิกแล้ว กำลังรอหยุดงานอย่างปลอดภัย'), 'bp2.14': ('Cancel work', 'ยกเลิกงาน')})

GUIDE.update({
    'bp4.prepare': ('Prepare Requirements for Unmapped BOQ Items', 'เตรียมแผนเบิกสำหรับรายการ BOQ ที่ยังไม่ Mapping'),
    'bp4.save': ('Prepare new source .xlsx', 'สร้างไฟล์ต้นทาง .xlsx ใหม่'),
    'bp4.next': ('Open the new source workbook, enter signed Period % in BOQ Requirement Input, save, then Export BOQ Payment Workbook using that saved source.', 'เปิดไฟล์ต้นทางใหม่ กรอก Period % ใน BOQ Requirement Input บันทึก แล้วส่งออก BOQ Payment Workbook โดยเลือกไฟล์ที่บันทึกนี้'),
})

GUIDE.update({
    'pr2.title': ('Payment Plan Report', 'รายงานแผนการจ่ายเงิน'),
    'pr2.browse': ('Open payment workbook…', 'เปิดไฟล์งวดงาน…'),
    'pr2.intro': ('Open a saved payment workbook to select work and preview its plan.', 'เปิดไฟล์งวดงานที่บันทึกไว้ เพื่อเลือกงานและดูตัวอย่างแผนการจ่ายเงิน'),
    'pr2.loading': ('Reading {file}…', 'กำลังอ่าน {file}…'),
    'pr2.ready': ('Source ready', 'ต้นทางพร้อมใช้งาน'),
    'pr2.warning': ('Review source issues ({n})', 'ตรวจสอบปัญหาต้นทาง ({n})'),
    'pr2.problems': ('Source details', 'รายละเอียดต้นทาง'),
    'pr2.source': ('{project}  •  {file}  •  {count} periods  •  {origin}', '{project}  •  {file}  •  {count} งวด  •  {origin}'),
    'pr2.select': ('Select work', 'เลือกรายการงาน'),
    'pr2.preview': ('Preview', 'ตัวอย่างรายงาน'),
    'pr2.search': ('Find WBS, activity ID or description', 'ค้นหา WBS รหัสกิจกรรม หรือชื่องาน'),
    'pr2.whole': ('Select project row', 'เลือกแถวโครงการ'),
    'pr2.clear': ('Clear selection', 'ล้างรายการที่เลือก'),
    'pr2.save': ('Save selection…', 'บันทึกรายการที่เลือก…'),
    'pr2.restore': ('Restore selection…', 'เปิดรายการที่บันทึก…'),
    'pr2.saved': ('Selection saved', 'บันทึกรายการแล้ว'),
    'pr2.restored': ('Selection restored', 'เปิดรายการที่บันทึกแล้ว'),
    'pr2.missing_schedule': ('{activity}: no payment requirements entered.', '{activity} ยังไม่มีการกรอกเกณฑ์การจ่ายเงินในทุกงวด'),
    'pr2.reconcile': ('Selected {selected}  +  Outside selection {remaining}  /  Project {project}', 'มูลค่าที่เลือก {selected}  +  นอกขอบเขต {remaining}  /  ทั้งโครงการ {project}'),
    'pr2.review': ('Review selected rows', 'ตรวจรายการที่เลือก'),
    'pr2.row_basis': ('Amount basis', 'ฐานมูลค่า'),
    'pr2.name': ('Work item', 'รายการงาน'),
    'pr2.state': ('Reporting role', 'สถานะการเลือก'),
    'pr2.selected': ('Selected', 'เลือกแล้ว'),
    'pr2.included': ('Detail in {parent}', 'รายละเอียดใน {parent}'),
    'pr2.represented': ('Covered by {parent}', 'รวมใน {parent}'),
    'pr2.pick': ('Click a row checkbox or press Space to toggle it.', 'คลิกช่องเลือกของแถว หรือกด Space เพื่อเลือกหรือยกเลิก'),
    'pr2.scope': ('{scope}  •  {rows} selected rows  •  {count}/{all} activities  •  {overlap} overlapping rows', '{scope}  •  เลือก {rows} แถว  •  {count}/{all} กิจกรรม  •  เลือกซ้อน {overlap} แถว'),
    'pr2.basis': ('Selected basis {selected}  /  Project {project}  •  Monetary coverage {coverage}', 'มูลค่าฐานที่เลือก {selected}  /  โครงการ {project}  •  ครอบคลุมตามมูลค่า {coverage}'),
    'pr2.partial': ('Partial project', 'บางส่วนของโครงการ'),
    'pr2.full': ('Full project', 'ทั้งโครงการ'),
    'pr2.empty': ('No selection', 'ยังไม่มีรายการที่เลือก'),
    'pr2.unknown': ('Unavailable', 'ไม่มีข้อมูลเพียงพอ'),
    'pr2.period': ('Period', 'เฉพาะงวด'),
    'pr2.cumulative': ('Cumulative', 'สะสม'),
    'pr2.eligible': ('Planned eligible date', 'วันที่แผนถึงเกณฑ์งวด'),
    'pr2.percent': ('Requirement %', 'ร้อยละตามแผน'),
    'pr2.money': ('Planned amount', 'มูลค่าตามแผน'),
    'pr2.status': ('Status', 'สถานะ'),
    'pr2.total': ('Selected total {total} ({percent})  •  Known amount {known}  •  Known activity basis {basis} ({n}/{all} activities)', 'ยอดรวมที่เลือก {total} ({percent})  •  ยอดที่ทราบ {known}  •  ฐานมูลค่าที่มีข้อมูล {basis} ({n}/{all} กิจกรรม)'),
    'pr2.retained': ('Visible known amount {visible}  •  Previously completed amount retained {kept}', 'ยอดที่ทราบในรายละเอียด {visible}  •  ยอดงานที่ครบแล้วซึ่งยังรวมในยอดสะสม {kept}'),
    'pr2.no_detail': ('No reportable rows in this period.', 'งวดนี้ไม่มีแถวรายละเอียดที่ต้องแสดง'),
    'pr2.invalid': ('Invalid selection file. Choose a saved Payment Plan selection.', 'ไฟล์รายการที่เลือกไม่ถูกต้อง กรุณาเปิดไฟล์รายการของรายงานแผนการจ่ายเงิน'),
    'pr2.revision': ('This selection belongs to another project or workbook revision. Open the original workbook or select the rows again.', 'รายการนี้มาจากโครงการหรือรุ่นไฟล์อื่น เปิดไฟล์ต้นทางรุ่นเดิมหรือเลือกรายการใหม่'),
    'pr2.filetype': ('Use the .paymentselection.json extension.', 'ใช้ไฟล์นามสกุล .paymentselection.json'),
    'pr2.failed': ('Could not open {file}. Check the file and prepare a compatible payment workbook. {error}', 'เปิด {file} ไม่ได้ ตรวจสอบไฟล์และเตรียมไฟล์งวดงานที่รองรับ รายละเอียด {error}'),
    'pr2.replace': ('Opening this workbook clears the current reporting selection. Continue?', 'การเปิดไฟล์นี้จะล้างรายการงานที่เลือกอยู่ ต้องการดำเนินการต่อหรือไม่'),
    'pr2.completed': ('Completed', 'ครบเกณฑ์'),
    'pr2.recompleted': ('Completed again', 'ครบเกณฑ์อีกครั้ง'),
    'pr2.reopened': ('Reopened', 'กลับมาต่ำกว่าเกณฑ์'),
    'pr2.adjusted_complete': ('Adjusted after completion', 'ปรับยอดหลังครบเกณฑ์'),
    'pr2.unresolved': ('Incomplete', 'ข้อมูลไม่ครบ'),
    'pr2.decrease': ('Decrease', 'ปรับลด'),
    'pr2.revision_id': ('Source revision', 'รุ่นข้อมูลต้นทาง'),
    'pr2.known_period': ('Selected period total {total} ({percent})  •  Known activity basis {basis} ({n}/{all} activities)', 'ยอดเฉพาะงวดที่เลือก {total} ({percent})  •  ฐานมูลค่าที่มีข้อมูล {basis} ({n}/{all} กิจกรรม)'),
    'pr2.selection_file': ('Payment Plan selection', 'รายการงานสำหรับรายงานแผนการจ่ายเงิน'),
    'pr2.book': ('Payment workbook', 'ไฟล์งวดงาน'),
})

GUIDE.update({
    'pr3.export': ('Export both Word reports…', 'ส่งออก Word ทั้งสองฉบับ…'),
    'pr3.destination': ('Choose where to create the report folder', 'เลือกที่จัดเก็บโฟลเดอร์รายงาน'),
    'pr3.folder': ('Name the new folder and report files. Choose an unused name.', 'ตั้งชื่อโฟลเดอร์ใหม่และไฟล์รายงาน เลือกชื่อที่ยังไม่มีในโฟลเดอร์ปลายทาง'),
    'pr3.start': ('Checking the selected source and destination…', 'กำลังตรวจสอบต้นทางและปลายทาง…'),
    'pr3.period': ('Preparing the period report…', 'กำลังสร้างรายงานเฉพาะงวด…'),
    'pr3.cumulative': ('Preparing the cumulative report…', 'กำลังสร้างรายงานสะสม…'),
    'pr3.cancel': ('Cancel export', 'ยกเลิกการส่งออก'),
    'pr3.cancelling': ('Finishing the current step…', 'กำลังจบขั้นตอนปัจจุบัน…'),
    'pr3.cancelled': ('Export cancelled.', 'ยกเลิกการส่งออกแล้ว'),
    'pr3.failed': ('Export failed. Check the source, destination name and write access. {error}', 'ส่งออกไม่สำเร็จ ตรวจไฟล์ต้นทาง ชื่อโฟลเดอร์ปลายทาง และสิทธิ์เขียนไฟล์ รายละเอียด {error}'),
    'pr4.stale': ('Payment workbook changed. Open it again before reviewing this plan.', 'ไฟล์ Payment เปลี่ยนแล้ว กรุณาเปิดใหม่ก่อนตรวจแผน'),
    'pr4.original': ('Original','ต้นฉบับ'),
    'pr4.adjusted': ('Adjusted · {name}','แผนปรับ · {name}'),
    'pr4.create': ('Create adjustment…','สร้างไฟล์ปรับแผน…'),
    'pr4.open': ('Open adjustment…','เปิดไฟล์ปรับแผน…'),
    'pr4.created': ('Edit cumulative percentages in {path}','แก้เปอร์เซ็นต์สะสมใน {path}'),
    'pr3.done': ('Both Word reports are ready in {folder}', 'รายงาน Word ทั้งสองฉบับอยู่ใน {folder}'),
})

GUIDE.update({
    'pu.source': ('Source Workbook', 'ไฟล์ Workbook ต้นทาง'),
    'pu.input': ('Payment Input', 'ข้อมูลแผนการจ่าย'),
    'pu.boq': ('BOQ Payment', 'งวดงาน BOQ'),
    'pu.save_excel': ('Save in Excel →', 'บันทึกใน Excel →'),
    'pu.open_report': ('Open Payment Plan Report…', 'เปิดรายงานแผนการจ่าย…'),
    'pu.select': ('1   Select work', '1   เลือกงาน'),
    'pu.adjust': ('2   Adjust plan', '2   ปรับแผน'),
    'pu.review': ('3   Review & export', '3   ตรวจและส่งออก'),
    'pu.excel': ('Adjust cumulative requirements in Excel', 'ปรับเปอร์เซ็นต์สะสมใน Excel'),
    'pu.instructions': ('Create a workbook for your selection, edit the blue percentage cells in Excel and save. Open the saved workbook here to review it.', 'สร้างไฟล์จากงานที่เลือก แก้เปอร์เซ็นต์ในช่องสีฟ้าด้วย Excel แล้วบันทึก เปิดไฟล์ที่บันทึกแล้วที่นี่เพื่อตรวจแผน'),
    'pu.current': ('Current report basis', 'แผนที่ใช้ในรายงาน'),
    'pu.use_original': ('Review original plan', 'ตรวจแผนต้นฉบับ'),
    'pu.to_adjust': ('Continue to adjustment →', 'ไปขั้นปรับแผน →'),
    'pu.to_review': ('Review plan →', 'ไปตรวจแผน →'),
    'pu.back': ('Back', 'ย้อนกลับ'),
})

GUIDE.update({
    'bpr.word': ('Word reports…', 'รายงาน Word…'),
    'bpr.title': ('BOQ Payment Plan Reports', 'รายงานแผนการจ่ายตาม BOQ'),
    'bpr.sources': ('1   Sources', '1   ต้นทาง'),
    'bpr.work': ('2   Select BOQ work', '2   เลือกงาน BOQ'),
    'bpr.review': ('3   Review & export', '3   ตรวจและส่งออก'),
    'bpr.search': ('Find BOQ code or description', 'ค้นหารหัส BOQ หรือชื่องาน'),
    'bpr.next': ('Select BOQ work →', 'ไปเลือกงาน BOQ →'),
    'bpr.scope': ('{rows} selected rows  ·  {count} of {all} BOQ items', 'เลือก {rows} แถว  ·  ครอบคลุม {count} จาก {all} รายการ BOQ'),
    'bpr.progress': ('Preparing BOQ reports…', 'กำลังสร้างรายงาน BOQ…'),
    'bpr.revision': ('Review the source revision difference before export.', 'ตรวจความแตกต่างของรุ่นต้นทางก่อนส่งออก'),
    'bpr.file': ('BOQ reporting selection', 'รายการ BOQ ที่เลือก'),
    'bpr.close': ('Close', 'ปิด'),
})

GUIDE.update({
    'bpr.active_rows': ('Active rows only', 'เฉพาะงานที่มียอดในงวด'),
    'bpr.all_rows': ('All selected rows', 'ทุกแถวที่เลือก'),
    'bpr.no_activity': ('No payment activity', 'ไม่มีรายการจ่ายในงวด'),
    'bpr.omitted': ('Rows with unavailable period amounts: {count}. See Source details.',
                    'ไม่ทราบยอดงวดของ {count} แถว ดูรายละเอียดต้นทาง'),
})

# UX-1 Fieldwork desktop: text stays at the presentation boundary.
GUIDE.update({
    'ux.check_source': ('Check source', 'ตรวจสอบไฟล์'),
    'ux.source_changed': ('Source changed. Check this workbook before continuing.', 'ไฟล์เปลี่ยนแล้ว กรุณาตรวจสอบก่อนทำงานต่อ'),
    'ux.close_unsaved': ('Mapping changes are not saved. Close and discard these in-memory changes?', 'การจับคู่ยังไม่ได้บันทึก ต้องการปิดและทิ้งการเปลี่ยนแปลงในหน่วยความจำหรือไม่?'),
    'ux.structure': ('Structure', 'โครงสร้าง'),
    'ux.hierarchy': ('BOQ WBS / Item', 'WBS / รายการ BOQ'),
    'ux.retry_save': ('Retry save', 'บันทึกอีกครั้ง'),
    'ux.copied': ('Copied {count} selected rows', 'คัดลอก {count} รายการแล้ว'),
    'ux.copy_selected': ('Copy selected rows', 'คัดลอกรายการที่เลือก'),
    'ux.ev': ('Earned Value', 'Earned Value'),
    'ux.ev_help': ('Generate or refresh EV using an explicit monetary source.', 'สร้างหรืออัปเดต EV โดยเลือกแหล่งมูลค่าให้ชัดเจน'),
    'ux.xml_help': ('Review workbook Amounts and export a separate P6 XML.', 'ตรวจสอบ Amount แล้วส่งออก P6 XML เป็นไฟล์ใหม่'),
    'ux.create_output': ('Creates a Progress workbook. Payment and EV are separate tasks.', 'สร้าง Workbook ความก้าวหน้า งาน Payment และ EV ทำแยกต่างหาก'),
    'ux.creating': ('Creating workbook. Wait for the completed output.', 'กำลังสร้าง Workbook โปรดรอไฟล์ผลลัพธ์'),
    'ux.create_ready': ('Ready: {path}\nNext: edit Actual progress in Excel, press F9 and Save.', 'พร้อมใช้งาน: {path}\nขั้นต่อไป: กรอกผลงานจริงใน Excel กด F9 แล้วบันทึก'),
    'ux.create_failed': ('Creation failed. Your inputs remain available; review the error and retry.', 'สร้างไม่สำเร็จ ข้อมูลที่เลือกยังอยู่ กรุณาตรวจสอบข้อผิดพลาดแล้วลองอีกครั้ง'),
})

GUIDE.update({
    'ux.allocation_context': ('Activity: {activity} | BOQ: {count} selected ({hidden} off page)', 'กิจกรรม: {activity} | BOQ: เลือก {count} รายการ ({hidden} นอกหน้า)'),
})

GUIDE.update({
    'ux.cut': ('Cut', 'ตัด'),
    'ux.copy': ('Copy', 'คัดลอก'),
    'ux.paste': ('Paste', 'วาง'),
    'ux.select_all': ('Select all', 'เลือกทั้งหมด'),
    'ux.guide.mapping': ('Mapping keyboard', 'แป้นพิมพ์ใน Mapping'),
    'ux.guide.mapping_help': ('Tab moves focus. Arrows navigate; Space checks the focused leaf. Ctrl+Space adds/removes BOQ checks; Shift+Up/Down selects a range. Ctrl+A selects the current BOQ page; use the selection menu for all filtered items. Ctrl+C copies checked rows. Delete unmaps only with a Mapping Tree focused. Structure edits have separate Undo/Redo. Drag the divider or focus it and use Left/Right. F11 enters Focus Mapping; Escape exits. Inputs can be folded to give the Trees more height.', 'Tab ย้ายโฟกัส ลูกศรเลื่อนแถว Space เลือกรายการ Ctrl+Space เพิ่ม/เอา BOQ ออกจากการเลือก Shift+ขึ้น/ลง เลือกช่วง Ctrl+A เลือก BOQ หน้าปัจจุบัน เมนูเลือกใช้เลือกทั้งหมดที่กรอง Ctrl+C คัดลอก Delete ยกเลิก Mapping เมื่อโฟกัสอยู่ที่ Tree เท่านั้น การแก้โครงสร้างมี Undo/Redo แยก ลากตัวแบ่งหรือโฟกัสแล้วกดซ้าย/ขวา F11 เข้า Focus Mapping และ Escape ออก พับส่วนไฟล์ต้นทางเพื่อเพิ่มพื้นที่ Tree'),
    'ux.guide.sources': ('Each task owns its sources', 'แต่ละงานเลือกไฟล์ต้นทางของตนเอง'),
    'ux.guide.sources_help': ('Create uses schedule XML. Mapping uses Progress and BOQ. Payment and Rebuild use the workbook selected in that workspace. BOQ reports review their own saved sources; they do not save unsaved Mapping. Changing Payment source text requires Check source again. A failed Mapping save leaves changes in memory: use Mapping > Save to retry, or File > Save As before closing.', 'Create ใช้ XML ส่วน Mapping ใช้ Progress กับ BOQ Payment และ Rebuild ใช้ไฟล์ที่เลือกในหน้านั้น รายงาน BOQ ตรวจสอบไฟล์ที่บันทึกแล้วและไม่บันทึก Mapping ที่ค้างไว้ เมื่อแก้ชื่อไฟล์ Payment ให้ตรวจสอบไฟล์อีกครั้ง หากบันทึก Mapping ไม่สำเร็จ ข้อมูลยังอยู่ในหน่วยความจำ ใช้เมนู Mapping > บันทึก เพื่อลองใหม่ หรือ File > บันทึกเป็น ก่อนปิด'),
})

GUIDE.update({
    'ux.replace_unsaved': ('Mapping changes have not been saved. Replace this workspace and discard those changes? Choose No, then use Mapping > Save to retry or File > Save As first.', 'การเปลี่ยนแปลง Mapping ยังไม่ได้บันทึก ต้องการแทนที่ข้อมูลและทิ้งการเปลี่ยนแปลงหรือไม่ เลือก No แล้วใช้เมนู Mapping > บันทึก เพื่อลองใหม่ หรือ File > บันทึกเป็น ก่อน'),
    'ux.recent_unavailable': ('Project saved; recent-project history could not be updated.', 'บันทึก Project แล้ว แต่ปรับปรุงประวัติรายการล่าสุดไม่ได้'),
})

GUIDE.update({'ux.mapping_unsaved': ('Changes in memory — not saved', 'ข้อมูลเปลี่ยนในหน่วยความจำ — ยังไม่ได้บันทึก')})

GUIDE.update({
    'ux2.open': ('Open…', 'เปิด…'),
    'ux2.export': ('Export Mapped Workbook…', 'ส่งออก Workbook ที่จับคู่แล้ว…'),
    'ux2.clear_mappings': ('Clear all mappings…', 'ล้าง Mapping ทั้งหมด…'),
})


GUIDE.update({
 'bwr.prepare_help': ('Optional: prepare requirements for BOQ items with no Activity mapping. Skip if not needed; continue with the new source workbook.', 'ทางเลือก: เตรียมแผนเบิกสำหรับรายการ BOQ ที่ไม่มี Mapping กับกิจกรรม ข้ามได้หากไม่ต้องใช้ และใช้ไฟล์ต้นทางใหม่หลังเตรียม'),
 'bwr.session_help': ('Saved session (*.progressstudio) containing BOQ mapping and embedded source snapshots.', 'ไฟล์โครงการ (*.progressstudio) ที่บันทึก BOQ Mapping และสำเนาข้อมูลต้นทางไว้'),
 'bwr.payment_help': ('Progress workbook (*.xlsx) with Payment Input and rebuilt Payment sheets. Recalculate and save in Excel before review.', 'ไฟล์ Progress (*.xlsx) ที่มีชีต Payment Input และ Payment หลัง Rebuild คำนวณและบันทึกใน Excel ก่อนตรวจสอบ'),
 'bwr.boq_help': ('Compatible BOQ workbook (*.xlsx). Leave blank to use the session BOQ snapshot; compatibility checks still apply.', 'ไฟล์ BOQ (*.xlsx) ที่เข้ากันได้ เว้นว่างเพื่อใช้ BOQ ใน session โดยยังต้องผ่านการตรวจสอบความเข้ากันได้'),
})

GUIDE.update({
    'bwr2.original': ('Original BOQ Payment Projection', 'แผน BOQ จากการคำนวณต้นฉบับ'),
    'bwr2.adjusted': ('Adjusted BOQ Payment Plan', 'แผน BOQ ที่ปรับแล้ว'),
    'bwr2.workbook': ('Adjusted BOQ workbook', 'ไฟล์แผน BOQ ที่ปรับแล้ว'),
    'bwr2.help': ('Select the BWR-1 workbook after editing Cumulative %, recalculating with F9 and saving in Excel. No session or original Payment workbook is needed. Inconsistent saved results must be recalculated and saved again.', 'เลือกไฟล์ BWR-1 หลังปรับ Cumulative % กด F9 และบันทึกใน Excel ไม่ต้องเลือก session หรือไฟล์ Payment ต้นฉบับ หากค่าคำนวณที่บันทึกไม่สอดคล้อง ต้องคำนวณและบันทึกใหม่'),
})
