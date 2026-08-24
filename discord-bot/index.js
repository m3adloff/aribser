require("dotenv").config();

const fs = require("node:fs");
const path = require("node:path");

const {
  Client,
  GatewayIntentBits,
  Partials,
  EmbedBuilder,
  ActionRowBuilder,
  ButtonBuilder,
  ButtonStyle,
  Events,
  PermissionsBitField,
  StringSelectMenuBuilder,
  StringSelectMenuOptionBuilder,
  ModalBuilder,
  TextInputBuilder,
  TextInputStyle,
} = require("discord.js");

const XLSX = require("xlsx");

const {
  createDatabase,
  replaceRecords,
  claimAvailableRecord,
  getRecord,
  updateRecord,
  logRecordAction,
  getStats,
  resetAssignments,
  getLogs,
} = require("./database");

const PREFIX = "!";
const DATA_FILE = path.resolve(
  process.env.DATA_FILE || path.join(__dirname, "data.xlsx"),
);
const DATABASE_FILE = path.resolve(
  process.env.DATABASE_FILE || path.join(__dirname, "data", "records.sqlite"),
);

const token = process.env.DISCORD_TOKEN;
const authorizedRoleId = process.env.AUTHORIZED_ROLE_ID;
const adminRoleId = process.env.ADMIN_ROLE_ID || authorizedRoleId;

const completedChannelId =
  process.env.COMPLETED_CHANNEL_ID || "1541132995489046610";

function log(level, message, error) {
  const suffix = error ? ` ${error.stack || error.message || error}` : "";

  if (level === "error" || process.env.LOG_LEVEL !== "silent") {
    process.stderr.write(
      `[${new Date().toISOString()}] ${level.toUpperCase()} ${message}${suffix}\n`,
    );
  }
}

function normalize(value) {
  return value === undefined || value === null ? "" : String(value).trim();
}

function readRecords(filename) {
  if (!fs.existsSync(filename)) {
    throw new Error(`Data file not found: ${filename}`);
  }

  const workbook = XLSX.readFile(filename, {
    cellDates: false,
  });

  const sheet = workbook.Sheets[workbook.SheetNames[0]];

  if (!sheet) {
    throw new Error("The workbook contains no sheets.");
  }

  const rows = XLSX.utils.sheet_to_json(sheet, {
    defval: "",
  });

  const records = rows
    .map((row, index) => {
      const keys = Object.fromEntries(
        Object.entries(row).map(([key, value]) => [
          key.toLowerCase().replace(/[^a-z0-9]/g, ""),
          normalize(value),
        ]),
      );

      const id = keys.id || keys.number || keys.recordid || String(index + 1);

      return {
        id: normalize(id),
        address: normalize(keys.address),
        city: normalize(keys.city),
        postalCode: normalize(keys.postalcode || keys.zip || keys.zipcode),
        fullName: normalize(keys.fullname || keys.name),
        title: normalize(keys.title),
        phone: normalize(keys.phonenumber || keys.phone),
        email: normalize(keys.email),
        notes: normalize(keys.notes || keys.comments || keys.comment),
      };
    })
    .filter((record) => Object.values(record).some(Boolean));

  if (!records.length) {
    throw new Error("The data file has no non-empty records.");
  }

  const seen = new Set();

  for (const record of records) {
    if (!record.id) {
      throw new Error("Every record must have an ID / Number.");
    }

    if (seen.has(record.id)) {
      throw new Error(`Duplicate record ID: ${record.id}`);
    }

    seen.add(record.id);
  }

  return records;
}

function isAuthorized(member) {
  return Boolean(
    authorizedRoleId && member?.roles?.cache?.has(authorizedRoleId),
  );
}

function isAdmin(member) {
  return Boolean(
    member?.permissions?.has(PermissionsBitField.Flags.Administrator) ||
      (adminRoleId && member?.roles?.cache?.has(adminRoleId)),
  );
}

function recordEmbed(record) {
  const fields = [
    {
      name: "Nom complet",
      value: record.full_name || record.fullName || "Non renseigné",
    },
    {
      name: "Adresse",
      value: record.address || "Non renseignée",
    },
    {
      name: "Ville",
      value: record.city || "Non renseignée",
      inline: true,
    },
    {
      name: "Code postal",
      value: record.postal_code || record.postalCode || "Non renseigné",
      inline: true,
    },
    {
      name: "Téléphone",
      value: record.phone || "Non renseigné",
      inline: true,
    },
    {
      name: "Adresse e-mail",
      value: record.email || "Non renseignée",
    },
  ];

  if (record.title) {
    fields.push({
      name: "Titre",
      value: record.title,
    });
  }

  if (record.notes) {
    fields.push({
      name: "Notes",
      value: record.notes,
    });
  }

  return new EmbedBuilder()
    .setColor(0x2563eb)
    .setTitle("Informations du dossier")
    .addFields(fields)
    .setFooter({
      text: `Référence : ${record.id}`,
    });
}

function controlEmbed() {
  return new EmbedBuilder()
    .setColor(0x1d4ed8)
    .setTitle("Dossiers disponibles")
    .setDescription(
      "Cliquez sur le bouton ci-dessous pour demander un dossier disponible.",
    )
    .setTimestamp();
}

function buttonRow() {
  return new ActionRowBuilder().addComponents(
    new ButtonBuilder()
      .setCustomId("get_record")
      .setLabel("Obtenir un dossier")
      .setStyle(ButtonStyle.Primary),
  );
}

function recordActionRow(recordId) {
  return new ActionRowBuilder().addComponents(
    new ButtonBuilder()
      .setCustomId(`record_edit:${recordId}`)
      .setLabel("Modifier")
      .setStyle(ButtonStyle.Secondary),

    new ButtonBuilder()
      .setCustomId(`record_hard:${recordId}`)
      .setLabel("Hard")
      .setStyle(ButtonStyle.Danger),

    new ButtonBuilder()
      .setCustomId(`record_done:${recordId}`)
      .setLabel("Done")
      .setStyle(ButtonStyle.Success),
  );
}

const editableFields = [
  ["full_name", "Nom complet"],
  ["address", "Adresse"],
  ["city", "Ville"],
  ["postal_code", "Code postal"],
  ["phone", "Téléphone"],
  ["email", "Adresse e-mail"],
  ["title", "Titre"],
  ["notes", "Notes"],
];

function editSelectRow(recordId) {
  return new ActionRowBuilder().addComponents(
    new StringSelectMenuBuilder()
      .setCustomId(`record_edit_select:${recordId}`)
      .setPlaceholder("Choisissez le champ à modifier")
      .addOptions(
        editableFields.map(([value, label]) =>
          new StringSelectMenuOptionBuilder().setLabel(label).setValue(value),
        ),
      ),
  );
}

function editModal(record, field) {
  const label = editableFields.find(([value]) => value === field)?.[1] || field;

  const current = String(record[field] || "").slice(0, 4000);

  return new ModalBuilder()
    .setCustomId(`record_edit_modal:${record.id}:${field}`)
    .setTitle(`Modifier : ${label}`)
    .addComponents(
      new ActionRowBuilder().addComponents(
        new TextInputBuilder()
          .setCustomId("new_value")
          .setLabel(label)
          .setStyle(TextInputStyle.Paragraph)
          .setValue(current || " ")
          .setRequired(false)
          .setMaxLength(4000),
      ),
    );
}

function csvEscape(value) {
  const text = String(value ?? "");

  return `"${text.replaceAll('"', '""')}"`;
}

if (!token || !authorizedRoleId) {
  log(
    "error",
    "Invalid configuration. DISCORD_TOKEN and AUTHORIZED_ROLE_ID are required.",
  );

  process.exitCode = 1;
} else {
  let db;

  try {
    db = createDatabase(DATABASE_FILE);

    const records = readRecords(DATA_FILE);

    replaceRecords(db, records);

    log("info", `Loaded ${records.length} records from ${DATA_FILE}`);
  } catch (error) {
    log(
      "error",
      "Startup failed while loading records or opening the database.",
      error,
    );

    if (db) db.close();

    db = null;
    process.exitCode = 1;
  }

  if (db) {
    const client = new Client({
      intents: [
        GatewayIntentBits.Guilds,
        GatewayIntentBits.GuildMessages,
        GatewayIntentBits.MessageContent,
      ],
      partials: [Partials.Channel],
    });

    client.once(Events.ClientReady, (readyClient) =>
      log("info", `Logged in as ${readyClient.user.tag}`),
    );

    // =========================
    // PREFIX COMMANDS
    // =========================

    client.on(Events.MessageCreate, async (message) => {
      if (message.author.bot || !message.content.startsWith(PREFIX)) {
        return;
      }

      const [command] = message.content
        .slice(PREFIX.length)
        .trim()
        .split(/\s+/);

      try {
        // =========================
        // !HELP
        // =========================

        if (command === "help") {
          const embed = new EmbedBuilder()
            .setColor(0x2563eb)
            .setTitle("🤖 Commandes du bot")
            .setDescription(
              [
                "`!button` — afficher le bouton de demande",
                "`!embed` — créer un embed personnalisé",
                "`!stats` — afficher les statistiques",
                "`!clear` — supprimer les messages",
                "`!reload` — recharger le fichier Excel",
                "`!reset` — réinitialiser les attributions",
                "`!export-logs` — recevoir les journaux",
                "`!help` — afficher cette liste",
              ].join("\n"),
            )
            .setTimestamp();

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});

          // =========================
          // !EMBED
          // =========================
        } else if (command === "embed") {
          if (!isAuthorized(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Vous n'avez pas l'autorisation d'utiliser cette commande.",
                  ),
              ],
            }));
          }

          const input = message.content.slice((PREFIX + "embed").length).trim();

          if (!input) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xf59e0b)
                  .setTitle("⚠️ Utilisation")
                  .setDescription(
                    "`!embed Titre | Description`\n\nExemple :\n`!embed Order Confirmation | Votre commande est en attente.`",
                  ),
              ],
            }));
          }

          const separatorIndex = input.indexOf("|");

          const title =
            separatorIndex === -1
              ? input
              : input.slice(0, separatorIndex).trim();

          const description =
            separatorIndex === -1 ? "" : input.slice(separatorIndex + 1).trim();

          if (!title) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Erreur")
                  .setDescription("Le titre de l'embed est obligatoire."),
              ],
            }));
          }

          const embed = new EmbedBuilder()
            .setTitle(title.slice(0, 256))
            .setColor(0x2563eb)
            .setTimestamp();

          if (description) {
            embed.setDescription(description.slice(0, 4096));
          }

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});

          // =========================
          // !BUTTON
          // =========================
        } else if (command === "button") {
          if (!isAuthorized(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Vous n'avez pas l'autorisation d'utiliser ce système.",
                  ),
              ],
            }));
          }

          await message.channel.send({
            embeds: [controlEmbed()],
            components: [buttonRow()],
          });

          await message.delete().catch(() => {});

          // =========================
          // !STATS
          // =========================
        } else if (command === "stats") {
          if (!isAdmin(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Cette commande est réservée aux administrateurs.",
                  ),
              ],
            }));
          }

          const stats = getStats(db);

          const embed = new EmbedBuilder()
            .setColor(0x2563eb)
            .setTitle("📊 Statistiques des dossiers")
            .addFields(
              {
                name: "📁 Total",
                value: String(stats.total),
                inline: true,
              },
              {
                name: "🟢 Disponibles",
                value: String(stats.available || 0),
                inline: true,
              },
              {
                name: "🔴 Utilisés",
                value: String(stats.used || 0),
                inline: true,
              },
            )
            .setTimestamp();

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});

          // =========================
          // !CLEAR
          // =========================
        } else if (command === "clear") {
          if (!isAuthorized(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Vous n'avez pas l'autorisation d'utiliser cette commande.",
                  ),
              ],
            }));
          }

          const amountArg = message.content
            .slice((PREFIX + "clear").length)
            .trim();

          const amount = Number(amountArg);

          if (!Number.isInteger(amount) || amount < 1 || amount > 100) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xf59e0b)
                  .setTitle("⚠️ Utilisation")
                  .setDescription(
                    "`!clear <nombre>`\n\nExemple : `!clear 50`\n\nMaximum : **100 messages**.",
                  ),
              ],
            }));
          }

          await message.delete().catch(() => {});

          const deleted = await message.channel.bulkDelete(amount, true);

          const confirmation = await message.channel.send({
            embeds: [
              new EmbedBuilder()
                .setColor(0x22c55e)
                .setTitle("🧹 Salon nettoyé")
                .setDescription(
                  `**${deleted.size}** message(s) ont été supprimé(s).`,
                )
                .setTimestamp(),
            ],
          });

          setTimeout(() => {
            confirmation.delete().catch(() => {});
          }, 5000);

          // =========================
          // !RESET
          // =========================
        } else if (command === "reset") {
          if (!isAdmin(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Cette commande est réservée aux administrateurs.",
                  ),
              ],
            }));
          }

          const count = resetAssignments(db);

          const embed = new EmbedBuilder()
            .setColor(0x22c55e)
            .setTitle("🔄 Réinitialisation terminée")
            .setDescription(`**${count}** dossier(s) réinitialisé(s).`)
            .setTimestamp();

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});

          // =========================
          // !RELOAD
          // =========================
        } else if (command === "reload") {
          if (!isAdmin(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Cette commande est réservée aux administrateurs.",
                  ),
              ],
            }));
          }

          const records = readRecords(DATA_FILE);

          replaceRecords(db, records);

          const embed = new EmbedBuilder()
            .setColor(0x22c55e)
            .setTitle("🔄 Fichier rechargé")
            .setDescription(
              `**${records.length}** dossier(s) rechargé(s).\nLes attributions déjà utilisées ont été conservées.`,
            )
            .setTimestamp();

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});

          // =========================
          // !EXPORT-LOGS
          // =========================
        } else if (command === "export-logs") {
          if (!isAdmin(message.member)) {
            return void (await message.reply({
              embeds: [
                new EmbedBuilder()
                  .setColor(0xef4444)
                  .setTitle("❌ Accès refusé")
                  .setDescription(
                    "Cette commande est réservée aux administrateurs.",
                  ),
              ],
            }));
          }

          const csv = [
            "record_id,discord_user_id,timestamp,action",
            ...getLogs(db).map((row) =>
              [row.record_id, row.discord_user_id, row.timestamp, row.action]
                .map(csvEscape)
                .join(","),
            ),
          ].join("\n");

          await message.author.send({
            content: "Journaux d'accès et d'attribution :",
            files: [
              {
                attachment: Buffer.from(csv),
                name: "journaux-acces.csv",
              },
            ],
          });

          const embed = new EmbedBuilder()
            .setColor(0x22c55e)
            .setTitle("📋 Journaux exportés")
            .setDescription(
              "Les journaux vous ont été envoyés en message privé.",
            )
            .setTimestamp();

          await message.channel.send({
            embeds: [embed],
          });

          await message.delete().catch(() => {});
        }
      } catch (error) {
        log("error", `Command failed: ${command}`, error);

        await message.reply({
          embeds: [
            new EmbedBuilder()
              .setColor(0xef4444)
              .setTitle("❌ Erreur")
              .setDescription(
                "Une erreur s'est produite. Veuillez réessayer plus tard.",
              ),
          ],
        });
      }
    });

    // =========================
    // INTERACTIONS
    // =========================

    client.on(Events.InteractionCreate, async (interaction) => {
      const supported =
        (interaction.isButton() &&
          ["get_record"].includes(interaction.customId)) ||
        (interaction.isButton() &&
          /^(record_edit|record_hard|record_done):/.test(
            interaction.customId,
          )) ||
        (interaction.isStringSelectMenu() &&
          interaction.customId.startsWith("record_edit_select:")) ||
        (interaction.isModalSubmit() &&
          interaction.customId.startsWith("record_edit_modal:"));

      if (!supported) return;

      try {
        // =========================
        // GET RECORD
        // =========================

        if (interaction.isButton() && interaction.customId === "get_record") {
          if (!isAuthorized(interaction.member)) {
            return void (await interaction.reply({
              content:
                "❌ Vous n'avez pas l'autorisation d'utiliser ce système.",
              ephemeral: true,
            }));
          }

          const record = claimAvailableRecord(db, interaction.user.id);

          if (!record) {
            return void (await interaction.reply({
              content: "❌ Aucun dossier n'est actuellement disponible.",
              ephemeral: true,
            }));
          }

          await interaction.reply({
            embeds: [recordEmbed(record)],
            components: [recordActionRow(record.id)],
            ephemeral: true,
          });

          // =========================
          // EDIT
          // =========================
        } else if (
          interaction.isButton() &&
          interaction.customId.startsWith("record_edit:")
        ) {
          const recordId = interaction.customId.slice("record_edit:".length);

          if (!getRecord(db, recordId, interaction.user.id)) {
            return void (await interaction.reply({
              content: "❌ Ce dossier ne vous est pas attribué.",
              ephemeral: true,
            }));
          }

          await interaction.update({
            content: "Choisissez la donnée à modifier :",
            components: [editSelectRow(recordId)],
          });
        } else if (
          interaction.isStringSelectMenu() &&
          interaction.customId.startsWith("record_edit_select:")
        ) {
          const recordId = interaction.customId.slice(
            "record_edit_select:".length,
          );

          const field = interaction.values[0];

          const record = getRecord(db, recordId, interaction.user.id);

          if (!record) {
            return void (await interaction.reply({
              content: "❌ Ce dossier ne vous est pas attribué.",
              ephemeral: true,
            }));
          }

          await interaction.showModal(editModal(record, field));

          // =========================
          // EDIT MODAL
          // =========================
        } else if (
          interaction.isModalSubmit() &&
          interaction.customId.startsWith("record_edit_modal:")
        ) {
          const [, recordId, field] = interaction.customId.split(":");

          const value = interaction.fields
            .getTextInputValue("new_value")
            .trim();

          const record = updateRecord(
            db,
            recordId,
            interaction.user.id,
            field,
            value,
          );

          if (!record) {
            return void (await interaction.reply({
              content: "❌ Impossible de modifier ce dossier.",
              ephemeral: true,
            }));
          }

          await interaction.reply({
            content: "✅ La modification a été enregistrée.",
            embeds: [recordEmbed(record)],
            components: [recordActionRow(record.id)],
            ephemeral: true,
          });

          // =========================
          // HARD
          // =========================
        } else if (
          interaction.isButton() &&
          interaction.customId.startsWith("record_hard:")
        ) {
          const recordId = interaction.customId.slice("record_hard:".length);

          if (!getRecord(db, recordId, interaction.user.id)) {
            return void (await interaction.reply({
              content: "❌ Ce dossier ne vous est pas attribué.",
              ephemeral: true,
            }));
          }

          logRecordAction(db, recordId, interaction.user.id, "HARD");

          await interaction.update({
            content: "🔴 Dossier marqué comme Hard.",
            components: [recordActionRow(recordId)],
          });

          // =========================
          // DONE
          // =========================
        } else if (
          interaction.isButton() &&
          interaction.customId.startsWith("record_done:")
        ) {
          const recordId = interaction.customId.slice("record_done:".length);

          const record = getRecord(db, recordId, interaction.user.id);

          if (!record) {
            return void (await interaction.reply({
              content: "❌ Ce dossier ne vous est pas attribué.",
              ephemeral: true,
            }));
          }

          const completedChannel =
            await client.channels.fetch(completedChannelId);

          if (!completedChannel || !completedChannel.isTextBased()) {
            throw new Error(
              "Le salon de validation est introuvable ou ne permet pas l'envoi de messages.",
            );
          }

          await interaction.user.send({
            embeds: [recordEmbed(record)],
          });

          await completedChannel.send({
            embeds: [recordEmbed(record)],
          });

          logRecordAction(db, recordId, interaction.user.id, "DONE");

          await interaction.update({
            content:
              "✅ Dossier terminé. Les informations ont été envoyées en message privé et dans le salon de validation.",
            components: [],
          });
        }
      } catch (error) {
        log("error", "Button interaction failed.", error);

        if (!interaction.replied && !interaction.deferred) {
          await interaction.reply({
            content:
              "❌ Une erreur s'est produite lors du traitement du dossier.",
            ephemeral: true,
          });
        }
      }
    });

    client.on("error", (error) => log("error", "Discord client error.", error));

    process.on("SIGINT", () => {
      db.close();
      client.destroy();
      process.exit(0);
    });

    process.on("SIGTERM", () => {
      db.close();
      client.destroy();
      process.exit(0);
    });

    client.login(token).catch((error) => {
      log(
        "error",
        "Discord login failed. Check DISCORD_TOKEN and bot intents.",
        error,
      );

      process.exitCode = 1;
    });
  }
}
