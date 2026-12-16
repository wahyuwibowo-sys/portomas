import React, { useEffect, useMemo, useState } from 'react';
import {
  extractDriveFileId,
  fetchDriveFileFallbackUrl,
  getDriveImageFallbackUrls,
} from '../utils/driveUploader';

interface DriveImageProps {
  src?: string;
  driveId?: string;
  alt: string;
  className?: string;
  fallback?: React.ReactNode;
}

export const DriveImage: React.FC<DriveImageProps> = ({
  src,
  driveId,
  alt,
  className,
  fallback = null,
}) => {
  const candidates = useMemo(() => getDriveImageFallbackUrls(src, driveId), [src, driveId]);
  const resolvedDriveId = useMemo(
    () => extractDriveFileId(driveId) || extractDriveFileId(src),
    [driveId, src]
  );

  const [attemptIndex, setAttemptIndex] = useState(0);
  const [bridgeUrl, setBridgeUrl] = useState<string | null>(null);
  const [exhausted, setExhausted] = useState(false);

  useEffect(() => {
    setAttemptIndex(0);
    setBridgeUrl(null);
    setExhausted(false);
  }, [src, driveId]);

  const activeSrc = bridgeUrl || candidates[attemptIndex] || '';

  if (!activeSrc || exhausted) {
    return <>{fallback}</>;
  }

  const handleError = () => {
    if (bridgeUrl) {
      setExhausted(true);
      return;
    }

    if (attemptIndex + 1 < candidates.length) {
      setAttemptIndex((prev) => prev + 1);
      return;
    }

    if (resolvedDriveId) {
      fetchDriveFileFallbackUrl(resolvedDriveId).then((url) => {
        if (url) {
          setBridgeUrl(url);
        } else {
          setExhausted(true);
        }
      });
    } else {
      setExhausted(true);
    }
  };

  return (
    <img
      src={activeSrc}
      alt={alt}
      referrerPolicy="no-referrer"
      onError={handleError}
      className={className}
    />
  );
};
