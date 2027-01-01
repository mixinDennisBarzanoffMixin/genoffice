/**
 * Resolves in a task of its own, so that what the person typed meanwhile goes first. Not a timer: a browser runs
 * those of a hidden tab once a second and later once a minute.
 */
export const afterTask = (): Promise<void> =>
  new Promise((resolve) => {
    const channel = new MessageChannel()
    channel.port1.onmessage = () => {
      channel.port1.close()
      resolve()
    }
    channel.port2.postMessage(null)
  })
