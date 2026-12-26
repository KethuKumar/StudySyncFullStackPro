

import dotenv from 'dotenv'

dotenv.config()

if(!process.env.MONGO_URI){
    throw new Error("mongo uri isn't present in env variable")
}
if (!process.env.JWT_SECRET) {
    throw new Error("jwt secret isn't present in env variable")
}

// const clientOrigins = (process.env.CLIENT_URL || "http://localhost:5173")
const clientOrigins = (process.env.CLIENT_URL || "https://study-sync-frontend-phi.vercel.app/")
    .split(",")
    .map((origin) => origin.trim())
    .filter(Boolean)

const config = {
    MONGO_URI:process.env.MONGO_URI,
    JWT_SECRET:process.env.JWT_SECRET,
    PORT: process.env.PORT,
    CLIENT_ORIGINS: clientOrigins,
}

export default config
