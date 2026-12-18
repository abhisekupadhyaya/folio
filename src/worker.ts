import { parentPort } from "node:worker_threads"
import { Session } from "./engine"

const port = parentPort!
let session: Session,
  generation = 0
port.on("message", async ({ id, action, args: a }) => {
  try {
    let result: unknown
    switch (action) {
      case "load": {
        const next = new Session(a.path, a.backup, (progress) => port.postMessage({ progress }))
        generation++
        session?.close()
        session = next
        break
      }
      case "model":
        result = session.model()
        break
      case "range":
        result = session.range(a.sheet, a.rows, a.col, a.width, a.formatted)
        break
      case "view":
        result = session.view(a.sheet, a.col, a.term, a.dir)
        break
      case "cancel":
        generation++
        break
      case "profile": {
        const token = ++generation
        result = await session.profile(a.sheet, a.col, () => generation !== token)
        break
      }
      case "find": {
        const token = ++generation
        result = await session.find(a.term, a.start, () => generation !== token)
        break
      }
      case "edit":
        result = session.edit(a.patch)
        break
      case "sync":
        break
      case "download":
        session.download(a.dest)
        break
      case "save":
        session.save(a.dest)
        break
      case "backup":
        result = session.backup()
        break
      default:
        throw Error("Unknown editor request.")
    }
    port.postMessage({ id, result })
  } catch (error) {
    port.postMessage({ id, error: error instanceof Error ? error.message : String(error) })
  }
})
