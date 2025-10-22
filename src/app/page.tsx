'use client';

import { useState } from 'react';
import { CheckCircleIcon, DocumentTextIcon, ExclamationTriangleIcon, InformationCircleIcon } from '@heroicons/react/24/outline';

export default function Home() {
  const [currentStep, setCurrentStep] = useState(0);
  const [formData, setFormData] = useState({
    personalData: {
      firstName: '',
      lastName: '',
      email: '',
      phone: '',
      address: '',
      city: '',
      zipCode: '',
      birthDate: '',
      taxId: ''
    },
    businessData: {
      activityType: '',
      activityDescription: '',
      startDate: '',
      expectedRevenue: '',
      bankAccount: '',
      bic: '',
      iban: ''
    }
  });

  const steps = [
    { id: 'overview', title: 'Übersicht', description: 'Allgemeine Informationen' },
    { id: 'personal', title: 'Persönliche Daten', description: 'Ihre persönlichen Angaben' },
    { id: 'business', title: 'Tätigkeitsdaten', description: 'Details zu Ihrer freiberuflichen Tätigkeit' },
    { id: 'checklist', title: 'Checkliste', description: 'Vorbereitung für ELSTER' },
    { id: 'summary', title: 'Zusammenfassung', description: 'Überprüfung aller Angaben' }
  ];

  const freiberuflicheTaetigkeiten = [
    { value: 'arzt', label: 'Arzt/Zahnarzt/Tierarzt' },
    { value: 'rechtsberatung', label: 'Rechtsberatung (Anwalt, Notar, Steuerberater)' },
    { value: 'technisch', label: 'Technische Beratung (Ingenieur, Architekt)' },
    { value: 'kuenstlerisch', label: 'Künstlerische Tätigkeit' },
    { value: 'wissenschaftlich', label: 'Wissenschaftliche Tätigkeit' },
    { value: 'journalistisch', label: 'Journalistische Tätigkeit' },
    { value: 'andere', label: 'Andere freiberufliche Tätigkeit' }
  ];

  const handleInputChange = (section: string, field: string, value: string) => {
    setFormData(prev => ({
      ...prev,
      [section]: {
        ...prev[section as keyof typeof prev],
        [field]: value
      }
    }));
  };

  const nextStep = () => {
    if (currentStep < steps.length - 1) {
      setCurrentStep(currentStep + 1);
    }
  };

  const prevStep = () => {
    if (currentStep > 0) {
      setCurrentStep(currentStep - 1);
    }
  };

  const renderStepContent = () => {
    switch (currentStep) {
      case 0:
        return (
          <div className="space-y-6">
            <div className="bg-blue-50 border border-blue-200 rounded-lg p-6">
              <h2 className="text-xl font-semibold text-blue-900 mb-4">Freiberufliche Tätigkeit bei ELSTER anmelden</h2>
              <p className="text-blue-800 mb-4">
                Diese Anwendung hilft Ihnen dabei, alle notwendigen Informationen für die Anmeldung 
                Ihrer freiberuflichen Tätigkeit bei ELSTER zu sammeln und vorzubereiten.
              </p>
              <div className="grid md:grid-cols-2 gap-4">
                <div className="flex items-start space-x-3">
                  <CheckCircleIcon className="h-6 w-6 text-green-600 mt-1" />
                  <div>
                    <h3 className="font-medium text-blue-900">Keine Gewerbeanmeldung</h3>
                    <p className="text-sm text-blue-700">Freiberufler sind von der Gewerbeordnung befreit</p>
                  </div>
                </div>
                <div className="flex items-start space-x-3">
                  <CheckCircleIcon className="h-6 w-6 text-green-600 mt-1" />
                  <div>
                    <h3 className="font-medium text-blue-900">Keine Gewerbesteuer</h3>
                    <p className="text-sm text-blue-700">Nur Einkommensteuer auf den Gewinn</p>
                  </div>
                </div>
                <div className="flex items-start space-x-3">
                  <ExclamationTriangleIcon className="h-6 w-6 text-yellow-600 mt-1" />
                  <div>
                    <h3 className="font-medium text-blue-900">Umsatzsteuer ab 22.000€</h3>
                    <p className="text-sm text-blue-700">Jahresumsatz (kann Kleinunternehmerregelung wählen)</p>
                  </div>
                </div>
                <div className="flex items-start space-x-3">
                  <InformationCircleIcon className="h-6 w-6 text-blue-600 mt-1" />
                  <div>
                    <h3 className="font-medium text-blue-900">ELSTER-Anmeldung</h3>
                    <p className="text-sm text-blue-700">Online über das ELSTER-Portal</p>
                  </div>
                </div>
              </div>
            </div>
            
            <div className="bg-white border border-gray-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-gray-900 mb-4">Typische freiberufliche Tätigkeiten</h3>
              <div className="grid md:grid-cols-2 gap-3">
                {freiberuflicheTaetigkeiten.map((taetigkeit) => (
                  <div key={taetigkeit.value} className="flex items-center space-x-2">
                    <CheckCircleIcon className="h-4 w-4 text-green-600" />
                    <span className="text-sm text-gray-700">{taetigkeit.label}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        );

      case 1:
        return (
          <div className="space-y-6">
            <h2 className="text-xl font-semibold text-gray-900">Persönliche Daten</h2>
            <div className="grid md:grid-cols-2 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Vorname *</label>
                <input
                  type="text"
                  value={formData.personalData.firstName}
                  onChange={(e) => handleInputChange('personalData', 'firstName', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Nachname *</label>
                <input
                  type="text"
                  value={formData.personalData.lastName}
                  onChange={(e) => handleInputChange('personalData', 'lastName', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">E-Mail *</label>
                <input
                  type="email"
                  value={formData.personalData.email}
                  onChange={(e) => handleInputChange('personalData', 'email', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Telefon</label>
                <input
                  type="tel"
                  value={formData.personalData.phone}
                  onChange={(e) => handleInputChange('personalData', 'phone', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
              <div className="md:col-span-2">
                <label className="block text-sm font-medium text-gray-700 mb-1">Straße und Hausnummer *</label>
                <input
                  type="text"
                  value={formData.personalData.address}
                  onChange={(e) => handleInputChange('personalData', 'address', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">PLZ *</label>
                <input
                  type="text"
                  value={formData.personalData.zipCode}
                  onChange={(e) => handleInputChange('personalData', 'zipCode', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Ort *</label>
                <input
                  type="text"
                  value={formData.personalData.city}
                  onChange={(e) => handleInputChange('personalData', 'city', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Geburtsdatum *</label>
                <input
                  type="date"
                  value={formData.personalData.birthDate}
                  onChange={(e) => handleInputChange('personalData', 'birthDate', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Steuer-ID *</label>
                <input
                  type="text"
                  value={formData.personalData.taxId}
                  onChange={(e) => handleInputChange('personalData', 'taxId', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="11 Ziffern"
                  required
                />
              </div>
            </div>
          </div>
        );

      case 2:
        return (
          <div className="space-y-6">
            <h2 className="text-xl font-semibold text-gray-900">Tätigkeitsdaten</h2>
            <div className="space-y-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Art der freiberuflichen Tätigkeit *</label>
                <select
                  value={formData.businessData.activityType}
                  onChange={(e) => handleInputChange('businessData', 'activityType', e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  required
                >
                  <option value="">Bitte wählen...</option>
                  {freiberuflicheTaetigkeiten.map((taetigkeit) => (
                    <option key={taetigkeit.value} value={taetigkeit.value}>
                      {taetigkeit.label}
                    </option>
                  ))}
                </select>
              </div>
              
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Detaillierte Beschreibung der Tätigkeit *</label>
                <textarea
                  value={formData.businessData.activityDescription}
                  onChange={(e) => handleInputChange('businessData', 'activityDescription', e.target.value)}
                  rows={4}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Beschreiben Sie Ihre freiberufliche Tätigkeit detailliert..."
                  required
                />
              </div>
              
              <div className="grid md:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Beginn der Tätigkeit *</label>
                  <input
                    type="date"
                    value={formData.businessData.startDate}
                    onChange={(e) => handleInputChange('businessData', 'startDate', e.target.value)}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    required
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Erwarteter Jahresumsatz (€)</label>
                  <input
                    type="number"
                    value={formData.businessData.expectedRevenue}
                    onChange={(e) => handleInputChange('businessData', 'expectedRevenue', e.target.value)}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="z.B. 50000"
                  />
                </div>
              </div>
              
              <div className="bg-yellow-50 border border-yellow-200 rounded-lg p-4">
                <h3 className="font-medium text-yellow-800 mb-2">Wichtiger Hinweis zur Umsatzsteuer</h3>
                <p className="text-sm text-yellow-700">
                  Ab einem Jahresumsatz von 22.000€ sind Sie umsatzsteuerpflichtig. 
                  Sie können jedoch die Kleinunternehmerregelung wählen und auf die Umsatzsteuer verzichten.
                </p>
              </div>
              
              <div className="grid md:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">IBAN *</label>
                  <input
                    type="text"
                    value={formData.businessData.iban}
                    onChange={(e) => handleInputChange('businessData', 'iban', e.target.value)}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="DE89 3704 0044 0532 0130 00"
                    required
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">BIC</label>
                  <input
                    type="text"
                    value={formData.businessData.bic}
                    onChange={(e) => handleInputChange('businessData', 'bic', e.target.value)}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="COBADEFFXXX"
                  />
                </div>
              </div>
            </div>
          </div>
        );

      case 3:
        return (
          <div className="space-y-6">
            <h2 className="text-xl font-semibold text-gray-900">Checkliste für ELSTER-Anmeldung</h2>
            
            <div className="bg-blue-50 border border-blue-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-blue-900 mb-4">Schritt-für-Schritt Anleitung</h3>
              <div className="space-y-4">
                <div className="flex items-start space-x-3">
                  <div className="flex-shrink-0 w-6 h-6 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">1</div>
                  <div>
                    <h4 className="font-medium text-blue-900">ELSTER-Zugang erstellen</h4>
                    <p className="text-sm text-blue-700">Registrieren Sie sich auf <a href="https://www.elster.de" target="_blank" rel="noopener noreferrer" className="underline">www.elster.de</a></p>
                  </div>
                </div>
                
                <div className="flex items-start space-x-3">
                  <div className="flex-shrink-0 w-6 h-6 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">2</div>
                  <div>
                    <h4 className="font-medium text-blue-900">Steuerliche Erfassung wählen</h4>
                    <p className="text-sm text-blue-700">Nach dem Login: "Steuerliche Erfassung" auswählen</p>
                  </div>
                </div>
                
                <div className="flex items-start space-x-3">
                  <div className="flex-shrink-0 w-6 h-6 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">3</div>
                  <div>
                    <h4 className="font-medium text-blue-900">Freiberufliche Tätigkeit auswählen</h4>
                    <p className="text-sm text-blue-700">"Gewerbeanmeldung/Freiberufler" → "Freiberufliche Tätigkeit"</p>
                  </div>
                </div>
                
                <div className="flex items-start space-x-3">
                  <div className="flex-shrink-0 w-6 h-6 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">4</div>
                  <div>
                    <h4 className="font-medium text-blue-900">Formular ausfüllen</h4>
                    <p className="text-sm text-blue-700">Alle Daten aus den vorherigen Schritten eintragen</p>
                  </div>
                </div>
                
                <div className="flex items-start space-x-3">
                  <div className="flex-shrink-0 w-6 h-6 bg-blue-600 text-white rounded-full flex items-center justify-center text-sm font-semibold">5</div>
                  <div>
                    <h4 className="font-medium text-blue-900">Antrag absenden</h4>
                    <p className="text-sm text-blue-700">Überprüfen und elektronisch übermitteln</p>
                  </div>
                </div>
              </div>
            </div>
            
            <div className="bg-white border border-gray-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-gray-900 mb-4">Benötigte Dokumente</h3>
              <div className="space-y-2">
                <div className="flex items-center space-x-2">
                  <CheckCircleIcon className="h-5 w-5 text-green-600" />
                  <span className="text-sm text-gray-700">Personalausweis oder Reisepass</span>
                </div>
                <div className="flex items-center space-x-2">
                  <CheckCircleIcon className="h-5 w-5 text-green-600" />
                  <span className="text-sm text-gray-700">Steuer-ID (11 Ziffern)</span>
                </div>
                <div className="flex items-center space-x-2">
                  <CheckCircleIcon className="h-5 w-5 text-green-600" />
                  <span className="text-sm text-gray-700">Bankverbindung (IBAN/BIC)</span>
                </div>
                <div className="flex items-center space-x-2">
                  <CheckCircleIcon className="h-5 w-5 text-green-600" />
                  <span className="text-sm text-gray-700">Qualifikationsnachweise (falls erforderlich)</span>
                </div>
              </div>
            </div>
            
            <div className="bg-green-50 border border-green-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-green-900 mb-4">Vorteile freiberuflicher Tätigkeit</h3>
              <div className="grid md:grid-cols-2 gap-4">
                <div className="space-y-2">
                  <div className="flex items-center space-x-2">
                    <CheckCircleIcon className="h-5 w-5 text-green-600" />
                    <span className="text-sm text-green-800">Keine Gewerbesteuer</span>
                  </div>
                  <div className="flex items-center space-x-2">
                    <CheckCircleIcon className="h-5 w-5 text-green-600" />
                    <span className="text-sm text-green-800">Keine Gewerbeanmeldung</span>
                  </div>
                </div>
                <div className="space-y-2">
                  <div className="flex items-center space-x-2">
                    <CheckCircleIcon className="h-5 w-5 text-green-600" />
                    <span className="text-sm text-green-800">Nur Einkommensteuer</span>
                  </div>
                  <div className="flex items-center space-x-2">
                    <CheckCircleIcon className="h-5 w-5 text-green-600" />
                    <span className="text-sm text-green-800">Einfachere Buchführung</span>
                  </div>
                </div>
              </div>
            </div>
          </div>
        );

      case 4:
        return (
          <div className="space-y-6">
            <h2 className="text-xl font-semibold text-gray-900">Zusammenfassung</h2>
            
            <div className="bg-gray-50 border border-gray-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-gray-900 mb-4">Ihre Angaben</h3>
              <div className="grid md:grid-cols-2 gap-6">
                <div>
                  <h4 className="font-medium text-gray-900 mb-2">Persönliche Daten</h4>
                  <div className="space-y-1 text-sm text-gray-700">
                    <p><strong>Name:</strong> {formData.personalData.firstName} {formData.personalData.lastName}</p>
                    <p><strong>E-Mail:</strong> {formData.personalData.email}</p>
                    <p><strong>Adresse:</strong> {formData.personalData.address}, {formData.personalData.zipCode} {formData.personalData.city}</p>
                    <p><strong>Geburtsdatum:</strong> {formData.personalData.birthDate}</p>
                    <p><strong>Steuer-ID:</strong> {formData.personalData.taxId}</p>
                  </div>
                </div>
                <div>
                  <h4 className="font-medium text-gray-900 mb-2">Tätigkeitsdaten</h4>
                  <div className="space-y-1 text-sm text-gray-700">
                    <p><strong>Tätigkeit:</strong> {freiberuflicheTaetigkeiten.find(t => t.value === formData.businessData.activityType)?.label}</p>
                    <p><strong>Beginn:</strong> {formData.businessData.startDate}</p>
                    <p><strong>Erwarteter Umsatz:</strong> {formData.businessData.expectedRevenue ? `${formData.businessData.expectedRevenue}€` : 'Nicht angegeben'}</p>
                    <p><strong>IBAN:</strong> {formData.businessData.iban}</p>
                  </div>
                </div>
              </div>
            </div>
            
            <div className="bg-blue-50 border border-blue-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-blue-900 mb-4">Nächste Schritte</h3>
              <ol className="space-y-2 text-sm text-blue-800">
                <li>1. Gehen Sie zu <a href="https://www.elster.de" target="_blank" rel="noopener noreferrer" className="underline font-medium">www.elster.de</a></li>
                <li>2. Melden Sie sich an oder registrieren Sie sich</li>
                <li>3. Wählen Sie "Steuerliche Erfassung"</li>
                <li>4. Wählen Sie "Freiberufliche Tätigkeit"</li>
                <li>5. Tragen Sie alle oben genannten Daten ein</li>
                <li>6. Überprüfen Sie alle Angaben</li>
                <li>7. Senden Sie den Antrag ab</li>
              </ol>
            </div>
            
            <div className="bg-yellow-50 border border-yellow-200 rounded-lg p-6">
              <h3 className="text-lg font-semibold text-yellow-900 mb-4">Wichtige Hinweise</h3>
              <ul className="space-y-2 text-sm text-yellow-800">
                <li>• Die Anmeldung sollte vor Beginn der Tätigkeit erfolgen</li>
                <li>• Bei Umsätzen über 22.000€ jährlich wird Umsatzsteuer fällig</li>
                <li>• Freiberufler sind von der Gewerbeordnung befreit</li>
                <li>• Es fallen keine Gewerbesteuer an</li>
                <li>• Buchführungspflicht besteht ab 60.000€ Umsatz</li>
              </ul>
            </div>
          </div>
        );

      default:
        return null;
    }
  };

  return (
    <div className="min-h-screen bg-gray-50">
      <div className="max-w-4xl mx-auto py-8 px-4 sm:px-6 lg:px-8">
        {/* Header */}
        <div className="text-center mb-8">
          <h1 className="text-3xl font-bold text-gray-900 mb-2">
            ELSTER Anmeldung für Freiberufler
          </h1>
          <p className="text-gray-600">
            Schritt-für-Schritt Anleitung zur Anmeldung Ihrer freiberuflichen Tätigkeit
          </p>
        </div>

        {/* Progress Bar */}
        <div className="mb-8">
          <div className="flex items-center justify-between">
            {steps.map((step, index) => (
              <div key={step.id} className="flex items-center">
                <div className={`flex items-center justify-center w-10 h-10 rounded-full border-2 ${
                  index <= currentStep 
                    ? 'bg-blue-600 border-blue-600 text-white' 
                    : 'bg-white border-gray-300 text-gray-500'
                }`}>
                  {index < currentStep ? (
                    <CheckCircleIcon className="h-6 w-6" />
                  ) : (
                    <span className="text-sm font-semibold">{index + 1}</span>
                  )}
                </div>
                <div className="ml-3 hidden sm:block">
                  <p className={`text-sm font-medium ${
                    index <= currentStep ? 'text-blue-600' : 'text-gray-500'
                  }`}>
                    {step.title}
                  </p>
                  <p className="text-xs text-gray-500">{step.description}</p>
                </div>
                {index < steps.length - 1 && (
                  <div className={`hidden sm:block w-16 h-0.5 ml-4 ${
                    index < currentStep ? 'bg-blue-600' : 'bg-gray-300'
                  }`} />
                )}
              </div>
            ))}
          </div>
        </div>

        {/* Content */}
        <div className="bg-white rounded-lg shadow-sm border border-gray-200 p-6 mb-8">
          {renderStepContent()}
        </div>

        {/* Navigation */}
        <div className="flex justify-between">
          <button
            onClick={prevStep}
            disabled={currentStep === 0}
            className={`px-4 py-2 rounded-md text-sm font-medium ${
              currentStep === 0
                ? 'bg-gray-100 text-gray-400 cursor-not-allowed'
                : 'bg-white text-gray-700 border border-gray-300 hover:bg-gray-50'
            }`}
          >
            Zurück
          </button>
          
          <button
            onClick={nextStep}
            disabled={currentStep === steps.length - 1}
            className={`px-4 py-2 rounded-md text-sm font-medium ${
              currentStep === steps.length - 1
                ? 'bg-gray-100 text-gray-400 cursor-not-allowed'
                : 'bg-blue-600 text-white hover:bg-blue-700'
            }`}
          >
            {currentStep === steps.length - 1 ? 'Abgeschlossen' : 'Weiter'}
          </button>
        </div>
      </div>
    </div>
  );
}
