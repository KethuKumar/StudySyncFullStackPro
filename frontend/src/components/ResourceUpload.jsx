import { useState } from "react";
import { useDispatch } from "react-redux";

import { uploadResource } from "../features/resource/resourceSlice";

import {
  FaCloudUploadAlt,
  FaFileAlt,
  FaCheckCircle,
} from "react-icons/fa";

const ResourceUpload = ({ groupId }) => {
  const [file, setFile] = useState(null);

  const [loading, setLoading] = useState(false);

  const dispatch = useDispatch();

  const handleUpload = async () => {
    if (!file) return;

    setLoading(true);

    await dispatch(
      uploadResource({
        file,
        groupId,
      })
    );

    setFile(null);

    setLoading(false);
  };

  return (
    <div className="w-full overflow-hidden rounded-3xl border border-white/10 bg-white/5 p-4 shadow-2xl backdrop-blur-xl sm:p-5">
      {/* Header */}
      <div className="mb-5 flex items-start gap-3">
        <div className="rounded-2xl bg-blue-500/20 p-3 text-blue-400 shrink-0">
          <FaCloudUploadAlt />
        </div>

        <div className="min-w-0">
          <h2 className="text-lg font-bold text-white sm:text-xl">
            Upload Resource
          </h2>

          <p className="text-sm text-gray-400">
            Share PDFs, notes & files
          </p>
        </div>
      </div>

      {/* Upload Area */}
      <label className="group flex w-full cursor-pointer flex-col items-center justify-center rounded-3xl border-2 border-dashed border-white/10 bg-black/20 px-4 py-8 text-center transition hover:border-blue-500/40 hover:bg-blue-500/5 sm:px-6 sm:py-10">
        <div className="flex h-14 w-14 items-center justify-center rounded-full bg-blue-500/10 text-2xl text-blue-400 transition group-hover:scale-110 sm:h-16 sm:w-16 sm:text-3xl">
          <FaCloudUploadAlt />
        </div>

        <h3 className="mt-5 text-base font-semibold text-white sm:text-lg">
          Click to upload file
        </h3>

        <p className="mt-2 text-xs text-gray-400 sm:text-sm">
          Drag & drop or browse from your computer
        </p>

        <input
          type="file"
          onChange={(e) => setFile(e.target.files[0])}
          className="hidden"
        />
      </label>

      {/* Selected File */}
      {file && (
        <div className="mt-5 flex w-full items-center justify-between gap-3 rounded-2xl border border-white/10 bg-white/5 p-3 sm:p-4">
          <div className="flex min-w-0 items-center gap-3">
            <div className="rounded-xl bg-green-500/20 p-3 text-green-400 shrink-0">
              <FaFileAlt />
            </div>

            <div className="min-w-0">
              <h4 className="truncate font-medium text-white">
                {file.name}
              </h4>

              <p className="text-sm text-gray-400">
                {(file.size / 1024 / 1024).toFixed(2)} MB
              </p>
            </div>
          </div>

          <FaCheckCircle className="shrink-0 text-green-400" />
        </div>
      )}

      {/* Upload Button */}
      <button
        onClick={handleUpload}
        disabled={!file || loading}
        className="mt-6 flex w-full items-center justify-center gap-3 rounded-2xl bg-linear-to-r from-blue-500 to-purple-500 px-4 py-4 text-sm font-semibold text-white transition hover:scale-[1.01] disabled:cursor-not-allowed disabled:opacity-50 sm:text-base"
      >
        <FaCloudUploadAlt />

        {loading ? "Uploading..." : "Upload Resource"}
      </button>
    </div>
  );
};

export default ResourceUpload;