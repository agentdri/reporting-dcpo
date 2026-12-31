import { useCallback, useEffect, useMemo, useState } from 'react'
import { UserPicker } from '../components/UserPicker'
import {
  createFormation,
  listMyFormations,
  saveFormationAttachmentUrl,
  uploadFormationAttachment,
  type FormationBeneficiary,
  type FormationRecord,
} from '../lib/formationService'
import './Formations.css'

interface FormationsProps {
  userName?: string
  userEmail?: string
}

const EMPTY_BENEFICIARY: FormationBeneficiary = { name: '', email: '' }

function formatDate(value: string): string {
  if (!value) return '—'
  const [year, month, day] = value.slice(0, 10).split('-')
  return `${day}/${month}/${year}`
}

function formatDateTime(value: string): string {
  if (!value) return '—'
  return new Date(value).toLocaleString('fr-FR', {
    dateStyle: 'short',
    timeStyle: 'short',
  })
}

export default function Formations({ userName, userEmail }: FormationsProps) {
  const [title, setTitle] = useState('')
  const [dateStart, setDateStart] = useState('')
  const [dateEnd, setDateEnd] = useState('')
  const [beneficiaries, setBeneficiaries] = useState<FormationBeneficiary[]>([{ ...EMPTY_BENEFICIARY }])
  const [attachment, setAttachment] = useState<File | null>(null)
  const [records, setRecords] = useState<FormationRecord[]>([])
  const [pendingSubmission, setPendingSubmission] = useState<{ id: number; attachmentUrl?: string } | null>(null)
  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState<string | null>(null)

  const refresh = useCallback(async () => {
    if (!userEmail) {
      setRecords([])
      setLoading(false)
      return
    }
    try {
      setRecords(await listMyFormations(userEmail))
    } catch (loadError) {
      console.error('Erreur chargement formations SharePoint', loadError)
      setError(loadError instanceof Error ? loadError.message : 'Chargement des formations impossible.')
    } finally {
      setLoading(false)
    }
  }, [userEmail])

  useEffect(() => { void refresh() }, [refresh])

  const validBeneficiaries = useMemo(
    () => beneficiaries.filter(person => person.email.trim()),
    [beneficiaries],
  )

  const updateBeneficiary = (index: number, name: string, email: string) => {
    setBeneficiaries(current => current.map((person, i) => i === index ? { name, email } : person))
  }

  const removeBeneficiary = (index: number) => {
    setBeneficiaries(current => current.length === 1
      ? [{ ...EMPTY_BENEFICIARY }]
      : current.filter((_, i) => i !== index))
  }

  const resetForm = () => {
    setTitle('')
    setDateStart('')
    setDateEnd('')
    setBeneficiaries([{ ...EMPTY_BENEFICIARY }])
    setAttachment(null)
    const input = document.getElementById('formation-attachment') as HTMLInputElement | null
    if (input) input.value = ''
  }

  const handleSubmit = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault()
    setError(null)
    if (!userEmail) {
      setError('Ton adresse e-mail est introuvable dans ton profil Office 365.')
      return
    }
    if (!pendingSubmission && !validBeneficiaries.length) {
      setError('Ajoute au moins un bénéficiaire Office 365.')
      return
    }
    if (!pendingSubmission && dateEnd < dateStart) {
      setError('La date de fin ne peut pas précéder la date de début.')
      return
    }
    if (!pendingSubmission && !attachment) {
      setError('Ajoute le justificatif de formation avant la soumission.')
      return
    }

    setSaving(true)
    let pending = pendingSubmission
    try {
      if (!pending) {
        const id = await createFormation({
          title,
          dateStart,
          dateEnd,
          beneficiaryEmails: validBeneficiaries.map(person => person.email),
        })
        pending = { id }
        setPendingSubmission(pending)
        await refresh()
      }

      if (!pending.attachmentUrl) {
        if (!attachment) throw new Error('Sélectionne le justificatif pour terminer la soumission.')
        pending = { ...pending, attachmentUrl: await uploadFormationAttachment(pending.id, attachment) }
        setPendingSubmission(pending)
      }

      const attachmentUrl = pending.attachmentUrl
      if (!attachmentUrl) throw new Error('Le lien du justificatif est indisponible pour terminer la soumission.')
      await saveFormationAttachmentUrl(pending.id, attachmentUrl)
      setPendingSubmission(null)
      resetForm()
      await refresh()
    } catch (submitError) {
      const detail = submitError instanceof Error ? submitError.message : 'La soumission a échoué.'
      setError(pending
        ? `La formation est déjà créée dans SharePoint. Réessaie l’étape restante : ${detail}`
        : detail)
    } finally {
      setSaving(false)
    }
  }

  const formLocked = saving || Boolean(pendingSubmission)

  return (
    <div className="formations-page">
      <header className="content-header formations-header">
        <div>
          <h2>Formations</h2>
          <p>Déclare une formation suivie et ses bénéficiaires.</p>
        </div>
      </header>

      <section className="formations-section" aria-labelledby="formation-form-title">
        <div className="formations-section-heading">
          <div>
            <h3 id="formation-form-title">Nouvelle formation</h3>
            <p>Déclarant : <strong>{userName || userEmail || 'Profil indisponible'}</strong></p>
          </div>
        </div>

        <form className="formations-form" onSubmit={handleSubmit}>
          {error && <div className="formations-error" role="alert">{error}</div>}

          <div className="form-field formations-title-field">
            <label htmlFor="formation-title">Intitulé de la formation *</label>
            <input
              id="formation-title"
              value={title}
              onChange={event => setTitle(event.target.value)}
              placeholder="Ex. Contrôle interne et gestion des risques"
              maxLength={255}
              required
              disabled={formLocked}
            />
          </div>

          <div className="formations-date-grid">
            <div className="form-field">
              <label htmlFor="formation-start">Date de début *</label>
              <input
                id="formation-start"
                type="date"
                value={dateStart}
                onChange={event => setDateStart(event.target.value)}
                required
                disabled={formLocked}
              />
            </div>
            <div className="form-field">
              <label htmlFor="formation-end">Date de fin *</label>
              <input
                id="formation-end"
                type="date"
                min={dateStart || undefined}
                value={dateEnd}
                onChange={event => setDateEnd(event.target.value)}
                required
                disabled={formLocked}
              />
            </div>
          </div>

          <div className="formations-beneficiaries">
            <div className="formations-field-heading">
              <div>
                <label>Bénéficiaires *</label>
                <p>Sélectionne les personnes dans l’annuaire Office 365.</p>
              </div>
              <button
                type="button"
                className="btn-cta btn-cta-ghost"
                onClick={() => setBeneficiaries(current => [...current, { ...EMPTY_BENEFICIARY }])}
                disabled={formLocked}
              >
                + Ajouter
              </button>
            </div>
            <div className="formations-beneficiary-list">
              {beneficiaries.map((person, index) => (
                <div className="formations-beneficiary-row" key={index}>
                  <UserPicker
                    selectedName={person.name}
                    selectedEmail={person.email}
                    onSelect={(name, email) => updateBeneficiary(index, name, email)}
                    onClear={() => updateBeneficiary(index, '', '')}
                    placeholder="Rechercher une personne..."
                    id={`formation-beneficiary-${index}`}
                    disabled={formLocked}
                  />
                  <button
                    type="button"
                    className="formations-remove-beneficiary"
                    onClick={() => removeBeneficiary(index)}
                    disabled={formLocked}
                    aria-label={`Retirer le bénéficiaire ${index + 1}`}
                    title="Retirer"
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          </div>

          <div className="form-field formations-attachment-field">
            <label htmlFor="formation-attachment">Justificatif de formation *</label>
            <input
              id="formation-attachment"
              type="file"
              accept=".pdf,.doc,.docx,.xls,.xlsx,.png,.jpg,.jpeg"
              onChange={event => setAttachment(event.target.files?.[0] ?? null)}
              required
              disabled={formLocked}
            />
            <small className="field-hint">PDF, document ou image.</small>
            {attachment && <span className="formations-file-name">{attachment.name}</span>}
          </div>

          <div className="formations-form-actions">
            <button type="button" className="btn-cta btn-cta-ghost" onClick={resetForm} disabled={formLocked}>
              Effacer
            </button>
            <button type="submit" className="btn-cta btn-cta-primary" disabled={saving || !userEmail}>
              {saving ? 'Soumission…' : pendingSubmission ? 'Réessayer la soumission' : 'Soumettre la formation'}
            </button>
          </div>
        </form>
      </section>

      <section className="formations-history" aria-labelledby="formations-history-title">
        <div className="formations-section-heading">
          <div>
            <h3 id="formations-history-title">Mes formations soumises</h3>
            <p>{records.length} formation{records.length === 1 ? '' : 's'}</p>
          </div>
        </div>

        {loading ? (
          <p className="loading-text">Chargement…</p>
        ) : records.length === 0 ? (
          <div className="formations-empty">Aucune formation soumise.</div>
        ) : (
          <div className="table-wrapper">
            <table className="data-table formations-table">
              <thead>
                <tr>
                  <th>Formation</th>
                  <th>Période</th>
                  <th>Bénéficiaires</th>
                  <th>Justificatif</th>
                  <th>Soumise le</th>
                  <th>Statut</th>
                </tr>
              </thead>
              <tbody>
                {records.map(record => (
                  <tr key={record.id}>
                    <td><strong>{record.title}</strong></td>
                    <td>{formatDate(record.dateStart)} – {formatDate(record.dateEnd)}</td>
                    <td>
                      <div className="formations-beneficiary-names">
                        {record.beneficiaryEmails.map(email => <span key={email}>{email}</span>)}
                      </div>
                    </td>
                    <td>
                      {record.attachmentUrl ? <a href={record.attachmentUrl} target="_blank" rel="noreferrer">Ouvrir le justificatif</a> : '—'}
                    </td>
                    <td>{formatDateTime(record.createdAt)}</td>
                    <td><span className="formations-status">Soumise</span></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  )
}
