import { DCPO_LISTE_FORMATIONSService } from '../generated/services/DCPO_LISTE_FORMATIONSService'
import type {
  DCPO_LISTE_FORMATIONSRead,
  DCPO_LISTE_FORMATIONSWrite,
} from '../generated/models/DCPO_LISTE_FORMATIONSModel'
import { getAllChunkedByMonth } from './sharePointPaging'

const FORMATION_ATTACHMENT_FLOW_URL =
  'https://default2bd82a682c7d4c43b0809b064410f6.cf.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/10/workflows/6d331d94115742a591f607fc815d0ad4/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=yoPfvo0VzuVY3b_oJOR7C9KOUjv41xdvSV7-Vsin1dU'
const FLOW_POLL_TIMEOUT_MS = 10 * 60 * 1000
const DEFAULT_FLOW_POLL_DELAY_MS = 2000

interface FormationAttachmentFlowRequest {
  fileName: string
  fileContent: string
  Choise?: string
  idItem: string
}

export interface FormationBeneficiary {
  name: string
  email: string
}

export interface FormationRecord {
  id: number
  title: string
  dateStart: string
  dateEnd: string
  beneficiaryEmails: string[]
  attachmentUrl: string
  createdAt: string
}

export async function listMyFormations(email: string): Promise<FormationRecord[]> {
  const all = await getAllChunkedByMonth<DCPO_LISTE_FORMATIONSRead>(DCPO_LISTE_FORMATIONSService, {
    from: '2000-01-01',
    to: new Date().toISOString().slice(0, 10),
    dateColumn: 'Created',
    orderBy: ['Created desc'],
  })
  const normalizedEmail = email.trim().toLowerCase()

  return all
    .filter(item => item.Author?.Email?.trim().toLowerCase() === normalizedEmail)
    .map(item => ({
      id: item.ID ?? 0,
      title: item.intitule_formation ?? item.Title ?? '',
      dateStart: item.dateDebutFormation ?? '',
      dateEnd: item.dateFinFormation ?? '',
      beneficiaryEmails: (item.beneficiairesFormation ?? '')
        .split(';')
        .map(value => value.trim())
        .filter(Boolean),
      attachmentUrl: item.lienPieceJointeJustificationForm ?? '',
      createdAt: item.Created ?? '',
    }))
    .sort((a, b) => b.createdAt.localeCompare(a.createdAt))
}

export async function createFormation(input: {
  title: string
  dateStart: string
  dateEnd: string
  beneficiaryEmails: string[]
}): Promise<number> {
  const payload: Omit<DCPO_LISTE_FORMATIONSWrite, 'ID'> = {
    Title: input.title.trim(),
    intitule_formation: input.title.trim(),
    dateDebutFormation: input.dateStart,
    dateFinFormation: input.dateEnd,
    beneficiairesFormation: input.beneficiaryEmails
      .map(email => email.trim().toLowerCase())
      .filter(Boolean)
      .join(';'),
  }
  const result = await DCPO_LISTE_FORMATIONSService.create(payload)
  if (!result.success || result.data?.ID == null) {
    throw new Error(result.error ? String(result.error) : 'SharePoint n’a pas retourné l’identifiant de la formation.')
  }
  return result.data.ID
}

function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onerror = () => reject(reader.error ?? new Error('Lecture du justificatif impossible.'))
    reader.onload = () => {
      if (typeof reader.result !== 'string') {
        reject(new Error('Le justificatif n’a pas pu être encodé.'))
        return
      }
      resolve(reader.result.split(',').pop() ?? '')
    }
    reader.readAsDataURL(file)
  })
}

export async function uploadFormationAttachment(itemId: number, file: File): Promise<string> {
  const fileContent = await fileToBase64(file)
  const payload: FormationAttachmentFlowRequest = {
    fileName: file.name,
    fileContent,
    Choise: 'Formation',
    idItem: String(itemId),
  }
  let response = await fetch(FORMATION_ATTACHMENT_FLOW_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload),
  })

  if (response.status === 202) {
    const location = response.headers.get('Location')
    if (!location) {
      throw new Error('Le flux a accepté le fichier (HTTP 202), mais son URL de suivi Location est absente ou inaccessible.')
    }

    const deadline = Date.now() + FLOW_POLL_TIMEOUT_MS
    while (response.status === 202 && Date.now() < deadline) {
      const retryAfter = response.headers.get('Retry-After')
      const retryAfterSeconds = retryAfter ? Number(retryAfter) : NaN
      const delay = Number.isFinite(retryAfterSeconds) && retryAfterSeconds > 0
        ? retryAfterSeconds * 1000
        : DEFAULT_FLOW_POLL_DELAY_MS
      await new Promise(resolve => setTimeout(resolve, delay))
      response = await fetch(location, { method: 'GET' })
    }

    if (response.status === 202) {
      throw new Error('Le flux traite encore le justificatif après 10 minutes. Vérifie son historique avant de relancer pour éviter un doublon.')
    }
  }

  if (!response.ok) {
    const detail = await response.text().catch(() => '')
    if (response.status === 502 && detail.includes('NoResponse')) {
      throw new Error('Le flux Power Automate a dépassé le délai de réponse synchrone (environ 120 secondes). Il peut continuer en arrière-plan : vérifie son historique avant de réessayer, afin d’éviter un doublon. Configure l’action Response en mode Asynchronous response.')
    }
    throw new Error(`Le flux Power Automate a répondu HTTP ${response.status}${detail ? ` : ${detail}` : '.'}`)
  }

  let result: {
    success?: boolean
    sharePointId?: number | string
    attachmentUrl?: string
    message?: string
  }
  try {
    result = await response.json()
  } catch {
    throw new Error('Le flux Power Automate n’a pas retourné de réponse JSON exploitable.')
  }
  if (result.success !== true) {
    throw new Error(result.message || 'Le flux Power Automate a signalé un échec.')
  }
  if (Number(result.sharePointId) !== itemId) {
    throw new Error(`Le flux a retourné un identifiant SharePoint inattendu (${result.sharePointId ?? 'absent'} au lieu de ${itemId}).`)
  }
  if (!result.attachmentUrl) {
    throw new Error('Le flux n’a pas retourné le lien de la pièce jointe.')
  }
  return result.attachmentUrl
}

export async function saveFormationAttachmentUrl(itemId: number, url: string): Promise<void> {
  const result = await DCPO_LISTE_FORMATIONSService.update(String(itemId), {
    lienPieceJointeJustificationForm: url,
  })
  if (!result.success) {
    throw new Error(result.error ? String(result.error) : 'SharePoint a refusé l’enregistrement du lien du justificatif.')
  }
}
