import type { StarterTemplate, UploadedWorkbook } from '../types/merge';

export function createSampleWorkbooks(): UploadedWorkbook[] {
  const now = new Date().toISOString();

  return [
    {
      id: 'sample_wb_clients',
      fileName: 'clients_q4_2026.xlsx',
      fileSize: 18420,
      uploadedAt: now,
      isSample: true,
      sheets: [
        {
          id: 'sample_sh_emea',
          fileId: 'sample_wb_clients',
          fileName: 'clients_q4_2026.xlsx',
          sheetName: 'Europe',
          headerRowIndex: 0,
          included: true,
          joinKey: 'Client_ID',
          columnPrefix: '',
          relationType: 'lookup',
          tableAlias: 'Europe',
          rawRows: [
            ['Client_ID', 'Full_Name', 'Company', 'Email', 'City', 'Plan', 'Amount_USD'],
            ['CL-101', 'Nadia Benali', 'Atelier Nord', 'nadia@ateliernord.fr', 'Lyon', 'Team', '1,440'],
            ['CL-102', 'Lukas Weber', 'Krono Logistics', 'l.weber@kronolog.de', 'Munich', 'Business', '3,600'],
            ['CL-103', 'Claire Moreau', 'Maison Serein', 'claire@maisonserein.be', 'Brussels', 'Starter', '720'],
          ],
        },
        {
          id: 'sample_sh_na',
          fileId: 'sample_wb_clients',
          fileName: 'clients_q4_2026.xlsx',
          sheetName: 'North_America',
          headerRowIndex: 0,
          included: true,
          joinKey: 'Client_ID',
          columnPrefix: '',
          relationType: 'lookup',
          tableAlias: 'North_America',
          rawRows: [
            ['Client_ID', 'Full_Name', 'Company', 'Email', 'City', 'Plan', 'Amount_USD'],
            ['CL-201', 'Daniel Brooks', 'Harborline Media', 'dbrooks@harborline.io', 'Boston', 'Business', '3,600'],
            ['CL-202', 'Priya Nair', 'Cedar & Co', 'priya@cedarco.com', 'Toronto', 'Team', '1,440'],
            ['CL-203', 'Sofia Morales', 'Verde Supply', 'sofia@verdesupply.com', 'Austin', 'Starter', '720'],
          ],
        },
      ],
    },
    {
      id: 'sample_wb_managers',
      fileName: 'account_managers.xlsx',
      fileSize: 9840,
      uploadedAt: now,
      isSample: true,
      sheets: [
        {
          id: 'sample_sh_managers',
          fileId: 'sample_wb_managers',
          fileName: 'account_managers.xlsx',
          sheetName: 'Assignments',
          headerRowIndex: 0,
          included: false,
          joinKey: 'Client_ID',
          columnPrefix: '',
          relationType: 'lookup',
          tableAlias: 'Assignments',
          rawRows: [
            ['Client_ID', 'Account_Manager', 'Renewal_Date', 'Payment_Terms'],
            ['CL-101', 'Marc Laurent', '2027-01-15', 'Net 30'],
            ['CL-102', 'Hannah Lindqvist', '2027-02-01', 'Net 30'],
            ['CL-103', 'Marc Laurent', '2027-01-20', 'Net 15'],
            ['CL-201', 'Owen Patel', '2027-01-10', 'Net 30'],
            ['CL-202', 'Owen Patel', '2027-03-01', 'Net 45'],
            ['CL-203', 'Grace Kim', '2027-02-14', 'Due on receipt'],
          ],
        },
      ],
    },
  ];
}

export function createBureauDecreeWorkbooks(): UploadedWorkbook[] {
  const now = new Date().toISOString();

  return [
    {
      id: 'sample_wb_bureau_members',
      fileName: 'bureau_members_ar.xlsx',
      fileSize: 21400,
      uploadedAt: now,
      isSample: true,
      sheets: [
        {
          id: 'sample_sh_bureau_members',
          fileId: 'sample_wb_bureau_members',
          fileName: 'bureau_members_ar.xlsx',
          sheetName: 'الأعضاء',
          headerRowIndex: 0,
          included: true,
          joinKey: 'رقم المكتب',
          columnPrefix: '',
          relationType: 'lookup',
          tableAlias: 'الأعضاء',
          rawRows: [
            ['رقم المكتب', 'الصفة', 'الاسم الشخصي و العائلي', 'رقم بطاقة التعريف الوطنية'],
            ['101', 'رئيس', 'أحمد الإدريسي', 'AB124589'],
            ['101', 'نائب الرئيس', 'فاطمة الزهراء بنعلي', 'CD238901'],
            ['101', 'الكاتب', 'يوسف التازي', 'EF341122'],
            ['101', 'العضو 1', 'سلمى العمراني', 'GH457788'],
            ['101', 'العضو 2', 'رشيد البقالي', 'IJ563344'],
            ['102', 'رئيس', 'كريم المنصوري', 'KL679900'],
            ['102', 'نائب الرئيس', 'نادية الشاوي', 'MN782211'],
            ['102', 'الكاتب', 'عمر الحسني', 'OP894455'],
            ['102', 'العضو 1', 'مريم الفاسي', 'QR906677'],
            ['102', 'العضو 2', 'طارق السليماني', 'ST018899'],
            ['103', 'رئيس', 'محمد أمين الراجي', 'BK119204'],
            ['103', 'نائب الرئيس', 'هند بوغالب', 'BK224518'],
            ['103', 'الكاتب', 'زكرياء الشرايبي', 'BK337812'],
            ['103', 'العضو 1', 'كوثر لمرابط', 'BK440923'],
            ['103', 'العضو 2', 'بلال الناصري', 'BK556137'],
            ['104', 'رئيس', 'عبد اللطيف بنجلون', 'JB610294'],
            ['104', 'نائب الرئيس', 'إيمان التلمساني', 'JB723845'],
            ['104', 'الكاتب', 'أنس الكتاني', 'JB835162'],
            ['104', 'العضو 1', 'سكينة الوزاني', 'JB947203'],
            ['104', 'العضو 2', 'معاذ الحداوي', 'JB058419'],
          ],
        },
      ],
    },
    {
      id: 'sample_wb_reserve_members',
      fileName: 'reserve_members_ar.xlsx',
      fileSize: 14600,
      uploadedAt: now,
      isSample: true,
      sheets: [
        {
          id: 'sample_sh_reserve_members',
          fileId: 'sample_wb_reserve_members',
          fileName: 'reserve_members_ar.xlsx',
          sheetName: 'الاحتياطيين',
          headerRowIndex: 0,
          included: true,
          joinKey: 'رقم المكتب',
          columnPrefix: '',
          relationType: 'list',
          tableAlias: 'الاحتياطيين',
          rawRows: [
            ['رقم المكتب', 'الصفة', 'الاسم الشخصي و العائلي', 'رقم بطاقة التعريف الوطنية'],
            ['101', 'عضو احتياطي', 'حسن المرابط', 'UV112233'],
            ['101', 'عضو احتياطي', 'ليلى زروالي', 'WX223344'],
            ['101', 'عضو احتياطي', 'إسماعيل بركات', 'YZ334455'],
            ['102', 'عضو احتياطي', 'أمينة القادري', 'AA445566'],
            ['102', 'عضو احتياطي', 'حمزة بلقاسم', 'BB556677'],
            ['102', 'عضو احتياطي', 'سارة الدريسي', 'CC667788'],
            ['103', 'عضو احتياطي', 'سفيان البوزيدي', 'DD771122'],
            ['103', 'عضو احتياطي', 'وفاء السملالي', 'EE882233'],
            ['103', 'عضو احتياطي', 'مهدي الخياطي', 'FF993344'],
            ['104', 'عضو احتياطي', 'نبيل التواتي', 'GG104455'],
            ['104', 'عضو احتياطي', 'ريم العلوي', 'HH215566'],
            ['104', 'عضو احتياطي', 'ياسين بنسعيد', 'II326677'],
          ],
        },
      ],
    },
    {
      id: 'sample_wb_bureau_locations',
      fileName: 'bureau_locations_ar.xlsx',
      fileSize: 7200,
      uploadedAt: now,
      isSample: true,
      sheets: [
        {
          id: 'sample_sh_bureau_locations',
          fileId: 'sample_wb_bureau_locations',
          fileName: 'bureau_locations_ar.xlsx',
          sheetName: 'المقرات',
          headerRowIndex: 0,
          included: true,
          joinKey: 'رقم المكتب',
          columnPrefix: '',
          relationType: 'lookup',
          tableAlias: 'المقرات',
          rawRows: [
            ['رقم المكتب', 'المقر'],
            ['101', 'مدرسة النصر الابتدائية - الحي الإداري'],
            ['102', 'إعدادية الأمل - شارع الحسن الثاني'],
            ['103', 'ثانوية ابن سيناء التأهيلية - حي المسيرة'],
            ['104', 'مدرسة الزرقطوني - وسط المدينة'],
          ],
        },
      ],
    },
  ];
}

export const STARTER_TEMPLATES: StarterTemplate[] = [
  {
    id: 'bureau-decree-ar',
    name: 'قرار تعيين المكتب المركزي (3 Excels)',
    description: 'Matches official decree layout with main roles + linked reserve members table.',
    dir: 'rtl',
    content: `## يقرر ما يلي:

**الفصل الأول:** يعين السيد **{{الاسم الشخصي و العائلي | where الصفة="رئيس"}}** الحامل لبطاقة التعريف الوطنية رقم **{{رقم بطاقة التعريف الوطنية | where الصفة="رئيس"}}** رئيسا للمكتب المركزي رقم **{{رقم المكتب}}** الكائن ب **{{المقر}}**.

**الفصل الثاني:** يعين السيد **{{الاسم الشخصي و العائلي | where الصفة="نائب الرئيس"}}** الحامل لبطاقة التعريف الوطنية رقم **{{رقم بطاقة التعريف الوطنية | where الصفة="نائب الرئيس"}}** نائبا لرئيس المكتب المركزي المشار إليه في الفصل الأول أعلاه.

**الفصل الثالث:** يعين السادة الآتية أسماؤهم أعضاء بنفس المكتب المركزي كل حسب صفته.

| الاسم الشخصي و العائلي | رقم بطاقة التعريف الوطنية | الصفة |
| --- | --- | --- |
| {{الاسم الشخصي و العائلي | where الصفة="الكاتب"}} | {{رقم بطاقة التعريف الوطنية | where الصفة="الكاتب"}} | الكاتب |
| {{الاسم الشخصي و العائلي | where الصفة="العضو 1"}} | {{رقم بطاقة التعريف الوطنية | where الصفة="العضو 1"}} | العضو 1 |
| {{الاسم الشخصي و العائلي | where الصفة="العضو 2"}} | {{رقم بطاقة التعريف الوطنية | where الصفة="العضو 2"}} | العضو 2 |

**الفصل الرابع:** يعين السادة الآتية أسماؤهم أعضاء احتياطيين بنفس المكتب المركزي.

| الاسم الشخصي و العائلي | رقم بطاقة التعريف الوطنية | الصفة |
| --- | --- | --- |
{{#الاحتياطيين}}
| {{الاسم الشخصي و العائلي}} | {{رقم بطاقة التعريف الوطنية}} | {{الصفة}} |
{{/الاحتياطيين}}`,
  },
  {
    id: 'renewal-letter',
    name: 'Client Renewal Summary',
    description: 'Clean formal summary ready for email or PDF export.',
    dir: 'ltr',
    content: `# Renewal Summary — {{Company}}

Hello **{{Full_Name}}**,

Thank you for partnering with us from **{{City}}**. Below is your upcoming subscription summary for reference.

| Field | Detail |
| --- | --- |
| Client ID | \`{{Client_ID}}\` |
| Current Plan | {{Plan}} |
| Annual Total | \${{Amount_USD}} |
| Renewal Date | {{Renewal_Date | To be confirmed}} |
| Account Manager | {{Account_Manager | Operations Team}} |

Please reply to this message if you would like to adjust seats, billing contact, or payment terms before renewal.

Best regards,
**Customer Operations**`,
  },
  {
    id: 'welcome-note',
    name: 'Onboarding Welcome',
    description: 'Friendly Markdown kickoff message with checklist.',
    dir: 'ltr',
    content: `# Welcome aboard, {{Full_Name}}

We have set up the **{{Plan}}** workspace for **{{Company}}** ({{City}}).

## Next steps
- Confirm primary contact email: **{{Email}}**
- Review your account ID: \`{{Client_ID}}\`
- Reach out to **{{Account_Manager | your onboarding lead}}** for training

> Tip: You can keep this template in Markdown and export every generated letter straight back into Excel.`,
  },
  {
    id: 'invoice-notice',
    name: 'Billing Notice',
    description: 'Compact payment reminder with fallback values.',
    dir: 'ltr',
    content: `## Billing Notice · {{Client_ID}}

**To:** {{Full_Name}} — {{Company}}
**Email:** {{Email}}
**Amount Due:** **\${{Amount_USD}}** ({{Plan}} plan)
**Terms:** {{Payment_Terms | Net 30}}

If payment has already been scheduled, please disregard this reminder.`,
  },
];
