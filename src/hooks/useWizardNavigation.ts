import { useCallback } from 'react'
import { useWizardStore } from '../store/wizardStore'
import { getActiveWaypoints } from '../lib/utils'

export function useWizardNavigation() {
  const {
    currentStep, nextStep, prevStep,
    tripType, destination, waypoints, useRecommendations,
    startDate, duration,
  } = useWizardStore()

  const baseStep1Ok = startDate.length > 0 && duration >= 1
  // Generic mode: destination optional. AI mode: a flight needs a destination;
  // a road trip needs at least one waypoint (the Trip Name is optional).
  const aiInputOk = tripType === 'road'
    ? getActiveWaypoints({ waypoints }).length > 0
    : destination.trim().length > 0
  const canAdvanceStep1 = useRecommendations ? baseStep1Ok && aiInputOk : baseStep1Ok
  const canAdvanceStep2 = true
  const canAdvanceStep3 = true

  const canAdvance =
    currentStep === 1
      ? canAdvanceStep1
      : currentStep === 2
        ? canAdvanceStep2
        : currentStep === 3
          ? canAdvanceStep3
          : false

  const handleNext = useCallback(() => {
    if (canAdvance) nextStep()
  }, [canAdvance, nextStep])

  const handlePrev = useCallback(() => {
    prevStep()
  }, [prevStep])

  return { currentStep, canAdvance, handleNext, handlePrev }
}
