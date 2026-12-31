/**
 * Bilan (lecture seule) des badges dont le QR n'est pas encore enregistré dans ScanHub :
 * le QR imprimé ne contient que le numéro du badge, ScanHub ne le connaît pas et l'application mobile le refusera.
 *   node scripts/bilan-qr-scanhub.js [chemin-du-fichier.xlsx]
 */
const ExcelJS = require("exceljs");
const { PrismaClient } = require("@prisma/client");

const db = new PrismaClient();
const notSynced = (qrCode, number) => !qrCode || qrCode === number;

async function main() {
  const out = process.argv[2] || "bilan-qr-scanhub.xlsx";
  const edition = await db.edition.findFirst({ where: { status: "ACTIVE", isDeleted: false }, select: { id: true, name: true, year: true } });
  if (!edition) throw new Error("Aucune édition active");

  const rows = [];

  const participations = await db.eventParticipation.findMany({
    where: { eventApplication: { editionId: edition.id, cancelledAt: null } },
    select: {
      badgeNumber: true,
      qrCode: true,
      createdAt: true,
      eventApplication: { select: { firstName: true, lastName: true, phone: true, email: true, region: { select: { name: true } } } },
    },
    orderBy: { createdAt: "asc" },
  });
  let participantsTotal = 0;
  for (const p of participations) {
    if (!p.badgeNumber) continue;
    participantsTotal += 1;
    if (!notSynced(p.qrCode, p.badgeNumber)) continue;
    const a = p.eventApplication;
    rows.push({
      type: "Participant",
      number: p.badgeNumber,
      name: `${a.firstName} ${a.lastName}`,
      region: a.region?.name ?? "",
      phone: a.phone,
      email: a.email,
      date: p.createdAt,
    });
  }

  const passes = await db.accessPass.findMany({
    where: { editionId: edition.id },
    select: { number: true, qrCode: true, fullName: true, category: true, organization: true, phone: true, email: true, status: true, createdAt: true },
    orderBy: { createdAt: "asc" },
  });
  for (const p of passes) {
    if (!notSynced(p.qrCode, p.number)) continue;
    rows.push({
      type: `Accès · ${p.category}${p.status !== "ACTIF" ? " (révoqué)" : ""}`,
      number: p.number,
      name: p.fullName,
      region: p.organization ?? "",
      phone: p.phone ?? "",
      email: p.email ?? "",
      date: p.createdAt,
    });
  }

  const badges = await db.userBadge.findMany({
    where: { editionId: edition.id, badge: { code: "AMBASSADEUR" } },
    select: { number: true, qrCode: true, awardedAt: true, user: { select: { name: true, email: true } } },
  });
  for (const b of badges) {
    if (!b.number || !notSynced(b.qrCode, b.number)) continue;
    rows.push({ type: "Ambassadeur", number: b.number, name: b.user?.name ?? "", region: "", phone: "", email: b.user?.email ?? "", date: b.awardedAt });
  }

  const count = type => rows.filter(row => row.type.startsWith(type)).length;
  console.log(`Édition ${edition.name} (${edition.year})`);
  console.log(`Participants : ${participantsTotal} badges, ${count("Participant")} sans QR ScanHub`);
  console.log(`Badges d'accès : ${passes.length} badges, ${count("Accès")} sans QR ScanHub`);
  console.log(`Ambassadeurs : ${badges.length} badges, ${count("Ambassadeur")} sans QR ScanHub`);

  const byRegion = {};
  for (const row of rows.filter(r => r.type === "Participant")) byRegion[row.region || "—"] = (byRegion[row.region || "—"] ?? 0) + 1;
  console.log("Participants sans QR par région :", JSON.stringify(byRegion));
  if (rows.length) {
    const first = rows[0].date.toISOString().slice(0, 16).replace("T", " ");
    const last = rows[rows.length - 1].date.toISOString().slice(0, 16).replace("T", " ");
    console.log(`Premier badge sans QR créé le ${first}, dernier le ${last} (UTC)`);
  }

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("QR non reconnus");
  sheet.columns = [
    { header: "Type", key: "type", width: 26 },
    { header: "N° badge", key: "number", width: 24 },
    { header: "Nom", key: "name", width: 32 },
    { header: "Région / structure", key: "region", width: 24 },
    { header: "Téléphone", key: "phone", width: 18 },
    { header: "E-mail", key: "email", width: 32 },
    { header: "Créé le", key: "date", width: 20 },
  ];
  sheet.getRow(1).font = { bold: true };
  rows.forEach(row => sheet.addRow({ ...row, date: row.date.toLocaleString("fr-FR") }));
  await workbook.xlsx.writeFile(out);
  console.log(`\n${rows.length} ligne(s) écrites dans ${out}`);
}

main()
  .catch(error => {
    console.error(error.message);
    process.exitCode = 1;
  })
  .finally(() => db.$disconnect());
