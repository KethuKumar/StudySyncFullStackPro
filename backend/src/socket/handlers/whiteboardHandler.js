

const whiteboardHandler = (io, socket) => {

    // draw event
    socket.on("draw", ({groupId, x0, y0, x1, y1, color, size}) => {
        if (!groupId) return;
        socket.to(groupId).emit("draw", {
            x0,
            y0,
            x1,
            y1,
            color,
            size
        })
    })

    // clear board 
    socket.on("clear_board", (groupId) => {
        if (!groupId) return;
        socket.to(groupId).emit("clear_board")
    })
}

export default whiteboardHandler
